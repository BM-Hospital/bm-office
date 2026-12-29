/**
 * Where a caret goes when somebody else's operation comes in: it stays at the text it stands in, whatever became of the
 * paragraph (joined to another, split before it, a table put in the middle of it).
 */
import type { Block, Paragraph } from '../../../word/src/types'
import { editPos, mapByDiff } from '../react/docx/merge'
import { plen, runsText, type RRun } from '../react/edit/rich'
import type { DocxOp, DPos } from './docx'
import { toldBy } from './docx-blocks'
import { parts } from './docx-text'

/** a place, and the text of the paragraph (of its part `k`) it is in */
export interface Place extends DPos {
  text: string
}

const textOf = (p: Paragraph) => runsText(p.runs as RRun[])
const isPara = (b: Block | undefined): b is Paragraph => b?.t === 'p' && b.pid !== undefined

/**
 * `d` as it is after `op`, which found the document as `d` has it. `start`: it is the start of a selection, which what
 * is put in there is not part of (a caret, and the end of a selection, stay before it)
 */
export function caretPast(d: Place, op: DocxOp, start = false): Place {
  if (op.t === 'text' && op.pid === d.pid) {
    let { o } = d
    let grown = 0
    let text = ''
    let from = 0
    for (const p of parts(op)) {
      const at = p.at - grown
      const [was, put] = [d.text.slice(at, at + p.del), runsText(p.ins as RRun[])]
      if (o > p.at && o < p.at + was.length) o = p.at + mapByDiff(o - p.at, was, put)
      else if (o > p.at || (o === p.at && !was && start)) o += put.length - was.length
      text += d.text.slice(from, at) + put
      from = at + was.length
      grown += put.length - was.length
    }
    return { ...d, o, text: text + d.text.slice(from) }
  }
  if (op.t === 'paras' && op.before.includes(d.pid)) {
    const row = op.before.indexOf(d.pid) + d.k
    const to = op.before[row] === d.pid ? editPos(op, row, d.o, start) : undefined
    const last = op.next.length - 1
    // (an operation of an older version, which does not say what it found: the text joined to another is at its end)
    const [i, o] = to ?? (op.next.some((p) => p.pid === d.pid) || last < 0 ? [-1, 0] : [last, Math.max(0, plen(op.next[last].runs as RRun[]) - d.text.length + d.o)])
    const p = op.next[i]
    if (p?.pid === undefined) return d
    let k = 0
    while (op.next[i - k - 1]?.pid === p.pid) k++
    return { pid: p.pid, k, o, text: textOf(p) }
  }
  if (op.t !== 'blocks') return d
  const { moved, into } = toldBy(op)
  const at = (pid: number, o: number): Place => {
    const p = op.next.find((b): b is Paragraph => isPara(b) && b.pid === pid)
    return p ? { pid, k: 0, o, text: textOf(p) } : { ...d, pid, k: 0, o }
  }
  // (an empty cell merged into another)
  const cell = into.get(d.pid)
  if (cell !== undefined) return at(cell, Infinity)
  const spans = d.k ? [] : moved.filter(([from]) => from === d.pid)
  if (!spans.length) return d
  // (at the cut it stays with the text before it, at the start of the paragraph with the text)
  const after = start || (!d.o && !!d.text)
  const here = spans.filter(([, a, b]) => a <= d.o && d.o <= b)
  const [, a, b, pid, g] = (after ? here[here.length - 1] : here[0]) ?? spans.filter(([, , b]) => b < d.o).pop() ?? spans[0]
  return at(pid, g + Math.max(a, Math.min(b, d.o)) - a)
}
