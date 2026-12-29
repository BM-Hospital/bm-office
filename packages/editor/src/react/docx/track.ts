/**
 * Tracked changes ("suggesting"): an edit made while tracking is turned into marks. Text taken out stays, marked
 * deleted (text the author had inserted is really removed); text put in is marked inserted. Works on the result of any
 * edit (typing, Backspace / Delete, paste, replacing a selection, several paragraphs) by comparing the paragraphs
 * before and after it, so every editing path is covered without touching them.
 *
 * A paragraph mark is one too: the one Enter puts in is inserted, one a join or a selection takes out stays, deleted, so
 * that its two paragraphs are still two (see `Paragraph.end`). So is a page break of the file that an edit takes out.
 * Where paragraph marks and text go out and something comes in, what comes in stands first: it is where the edit would
 * have it, in the first of the paragraphs, and the ones after stay as they were.
 *
 * Not tracked: formatting, pictures and other objects (removed for real; one already deleted in the file stays
 * deleted). The reference of a note with a mark of its own is, with that mark. What is cut or dragged away is, every
 * kind of it: pictures, text boxes, shapes (charts, lines, the marks of a field), page number fields and references.
 */
import type { Block, Inline, Paragraph, TrackMark } from '../../../../word/src/types'
import { goesWith } from '../../../../word/src/spec'
import { findAll } from '../../../../excel/src/find'
import { normalize, plen, rlen, runsText, shiftPa, splitRuns, type RRun, type Sel } from '../edit/rich'

/**
 * A character, or what stands between two entries: the mark of the paragraph `of`, or (`part`) the page break after the
 * part `of`, that cuts a paragraph in two. `tc`: the change of the mark, or of the break
 */
type Tok = { b: true; of: number; part: boolean; tc?: TrackMark } | { b?: false; ch: string; run: Inline; tc?: TrackMark; obj?: boolean }
type Char = Extract<Tok, { b?: false }>

const isText = (t: Tok): t is Char => !t.b

function flatten(paras: Paragraph[]): Tok[] {
  const out: Tok[] = []
  paras.forEach((p, i) => {
    if (i > 0) {
      const part = p.pid !== undefined && paras[i - 1].pid === p.pid
      out.push({ b: true, of: i - 1, part, tc: part ? p.br?.tc : paras[i - 1].end })
    }
    for (const r of p.runs) {
      if (r.t === 'text') for (const ch of r.text.split('')) out.push({ ch, run: r, tc: r.tc })
      else out.push({ ch: '￼', run: r, obj: true, tc: r.tc })
    }
  })
  return out
}

const alike = (a: Tok, b: Tok) => (a.b || b.b ? !!a.b && !!b.b : a.ch === b.ch)
const same = (a: Tok, b: Tok) => alike(a, b) && (!!a.b || !(a as { obj?: boolean }).obj || (a as { run?: Inline }).run === (b as { run?: Inline }).run)
/** the reference of a note whose mark is the text after it: it is deleted as that text is */
const marked = (t: Tok | undefined) => !!t && isText(t) && t.run.t === 'ref' && t.run.own !== undefined
const high = (t: Tok | undefined) => !!t && isText(t) && /[\uD800-\uDBFF]/.test(t.ch)

/** global offset of a position in a list of paragraphs addressed from `pa0` (paragraph marks count one) */
function globalOf(paras: Paragraph[], pa0: string, pa: string, o: number): number | undefined {
  let g = 0
  for (let j = 0; j < paras.length; j++) {
    if (shiftPa(pa0, j) === pa) return g + o
    g += plen(paras[j].runs as RRun[]) + 1
  }
  return undefined
}

function localOf(lens: number[], pa0: string, g: number): { pa: string; o: number } {
  for (let j = 0; j < lens.length; j++) {
    if (g <= lens[j] || j === lens.length - 1) return { pa: shiftPa(pa0, j), o: Math.min(g, lens[j]) }
    g -= lens[j] + 1
  }
  return { pa: pa0, o: 0 }
}

/** runs as text to compare them by, however they are cut and their keys ordered */
const said = (runs: Inline[]) => JSON.stringify(normalize(runs as RRun[]), (_, v: unknown) => (v && typeof v === 'object' && !Array.isArray(v) ? Object.fromEntries(Object.entries(v).sort(([a], [b]) => (a < b ? -1 : 1))) : v))

/** rebuilds runs from tokens: characters of the same source run with the same mark join */
function runsOf(toks: Char[]): Inline[] {
  const out: Inline[] = []
  let cur: { run: Inline; tc?: TrackMark; text: string } | null = null
  const flush = () => {
    if (!cur) return
    const { tc: _old, ...rest } = cur.run as Inline & { tc?: TrackMark }
    out.push({ ...(rest as Inline & { t: 'text' }), text: cur.text, ...(cur.tc ? { tc: cur.tc } : {}) })
    cur = null
  }
  for (const t of toks) {
    if (t.obj) {
      flush()
      out.push(t.tc === (t.run as { tc?: TrackMark }).tc ? t.run : ({ ...t.run, tc: t.tc } as Inline))
      continue
    }
    if (cur && cur.run === t.run && cur.tc === t.tc) cur.text += t.ch
    else {
      flush()
      cur = { run: t.run, tc: t.tc, text: t.ch }
    }
  }
  flush()
  return normalize(out as RRun[]) as Inline[]
}

/**
 * The edit `before` → `next` (paragraphs at `pa0`, the caret `sel` after it, `selBefore` before it) made by the author
 * of `mark`, as tracked changes. `keep`: the characters at the start of the first paragraph and at the end of the last
 * that the edit does not replace (see `ReplaceOpts.keep`); not given by a command that changes no text. `marks`: whether
 * the file the document is saved as can say that a paragraph mark is a change.
 */
export function trackEdit(before: Paragraph[], next: Paragraph[], pa0: string, sel: Sel, selBefore: Sel | null, mark: TrackMark, keep?: [head: number, tail: number], marks = true, objects = false): { next: Paragraph[]; sel: Sel } {
  const B = flatten(before)
  const N = flatten(next)
  // the same text (a format, a comment): nothing for the marks to say
  if (!keep && B.length === N.length && B.every((t, i) => alike(t, N[i]))) return { next, sel }
  // the unchanged start / end can't reach into what the edit replaced (else "24%" → "31%" would read as "24" → "31",
  // the "%" matched on the wrong side). The caret says nothing about that: Replace all edits away from it.
  const [maxP, maxS] = keep ?? [B.length, B.length]
  const ga = selBefore ? globalOf(before, pa0, selBefore.a.pa, selBefore.a.o) : undefined
  let p = 0
  while (p < maxP && p < B.length && p < N.length && same(B[p], N[p])) p++
  // (before a note's reference is before its mark too: a letter of the mark was deleted, the reference is where it was)
  if (p === maxP && marked(B[p]) && p < N.length && same(B[p], N[p])) p++
  if (high(B[p - 1])) p--
  let s = 0
  while (s < maxS && s < B.length - p && s < N.length - p && same(B[B.length - 1 - s], N[N.length - 1 - s])) s++
  if (s > 0 && /[\uDC00-\uDFFF]/.test((B[B.length - s] as { ch?: string }).ch ?? '')) s--
  const removed = B.slice(p, B.length - s)
  const inserted = N.slice(p, N.length - s)
  const tracked = (t: Tok) => isText(t) || marks
  if (!removed.some(tracked) && !inserted.some(tracked)) return { next, sel }

  // A change right next to one of the same kind by the same author, made since the document was opened, goes on with
  // it, under its mark: letters typed one after another are one insertion of when it began, as in Word. (Every edit
  // comes with a mark of its own time, and runs join only under the same mark: a word typed across the end of a second
  // was two insertions.) A change read from the file has its w:id: it was made before, and what is typed now is a
  // change of its own, of now, also when the author's name is the same (two people who never set one are both "Me").
  const own = (t: Tok | undefined, k: TrackMark['k']): TrackMark | undefined => {
    if (!t || !isText(t) || (t.obj && !marked(t)) || !t.tc || t.tc.k !== k || t.tc.author !== mark.author || t.tc.mv || t.tc.id !== undefined) return undefined
    // (a deletion of text someone inserted carries that insertion: it belongs to that text, not to the change)
    const { ins: theirs, ...plain } = t.tc
    return theirs ? plain : t.tc
  }
  const left = p > 0 ? B[p - 1] : undefined
  const right = s > 0 ? B[B.length - s] : undefined

  // what stays of the removed text: deleted marks. The author's own insertion taken out again is gone for good;
  // someone else's becomes a deletion, so the reviewer still sees it. Objects go for real, unless already deleted.
  // (an object the edit puts back as it was, a deleted one a selection goes over, is not taken out: it would be twice)
  // (every kind of run that is no text: a picture, a page number field, a text box, a shape, a reference)
  // (`objects`: what is cut stays too, struck out: it is put in elsewhere, and rejecting that has to give it back here)
  const struckToo = (t: Tok) => objects && isText(t) && /^(ref|field|shape|img|box)$/.test(t.run.t)
  const back = new Set(inserted.flatMap((t) => (isText(t) && t.obj ? [t.run] : [])))
  const mine = (t: Tok) => t.tc?.k === 'ins' && t.tc.author === mark.author
  const stays = removed.filter((t) => (isText(t) ? !(t.obj && back.has(t.run)) && (t.tc?.k === 'del' || ((!t.obj || marked(t) || struckToo(t)) && !mine(t))) : marks && !mine(t)))
  const chars = stays.filter(isText)
  // (what comes in stands before what stays, where that holds paragraph marks: see above)
  const leads = inserted.length > 0 && stays.some((t) => t.b)
  /** where in `next` what stays is put back */
  const at = leads ? N.length - s : p
  const struck = (t: Tok | undefined) => !!t && isText(t) && t.tc?.k !== 'del'
  const text = (t: Tok) => isText(t) && !t.obj
  // In the paragraph, the text before the edit is followed by what stays (deletions made before, and the text struck
  // out now), then by the new text, then by the text after the edit. A change goes on with the one beside it only when
  // all of it touches that one: the text struck out is of one piece (no deletion made before in it), the new text is
  // text only (a paragraph mark or an object splits it), and nothing else is between them.
  let first = -1
  let last = -1
  chars.forEach((t, i) => {
    if (!struck(t)) return
    if (first < 0) first = i
    last = i
  })
  // (a note's reference struck out with the last letter of its mark: it goes on with the letters struck out before)
  if (first >= 0 && first < last && marked(chars[first]) && !struck(chars[first + 1])) first = chars.findIndex((t, i) => i > first && struck(t))
  const piece = first >= 0 && chars.slice(first, last + 1).every(struck)
  const del: TrackMark =
    (piece ? own(first > 0 ? chars[first - 1] : left, 'del') ?? own(last < chars.length - 1 ? chars[last + 1] : inserted.length ? undefined : right, 'del') : undefined) ??
    { ...mark, k: 'del' }
  const struckOut = (t: Tok): TrackMark => (t.tc?.k === 'del' ? t.tc : t.tc?.k === 'ins' ? { ...del, ins: t.tc } : del)
  const kept = stays.map((t) => ({ ...t, tc: struckOut(t) }))
  const ins: TrackMark =
    (inserted.length && inserted.every(text) ? own(stays.length && !leads ? stays[stays.length - 1] : left, 'ins') ?? own(right, 'ins') : undefined) ?? { ...mark, k: 'ins' }

  // the paragraphs of `next`, the kept text put back where the removal was, the new text and paragraph marks marked. A
  // paragraph mark that is kept ends a paragraph again: the one it was the mark of, as that one was
  const out: Paragraph[] = []
  let toks: Char[] = []
  /** what follows the last mark or page break that was kept is this one, until a boundary of `next` ends it */
  let after: Paragraph | undefined
  const whole = new Set(before)
  // Whether the paragraph being put together starts behind a page break, and which, is said by the boundary before it:
  // never by the paragraph whose look it takes. (So a break stays, or stays as deleted, wherever in the removal the
  // author's own marks, which go without a trace, lie.)
  let opening = next[0].br
  const close = (look: Paragraph, end: TrackMark | undefined) => {
    // (`pb`: a page starts there, which is so behind a break: what follows the paragraph in the editor goes by it)
    const shell = look.br === opening ? look : { ...look, br: opening, pb: !!opening || (!look.br && look.pb), edited: true }
    const runs = runsOf(toks)
    // (one that is as it was is left so, not written anew. A copy of a room leaves what a change does not say anything
    // about as the file has it, and all copies must write alike)
    out.push(whole.has(shell) && shell.end === end && said(shell.runs) === said(runs) ? shell : { ...shell, runs, edited: true, ...(end || shell.end ? { end } : {}) })
    toks = []
  }
  // A paragraph mark says how its paragraph looks: a kept one ends a paragraph that looks as that one did, also behind
  // what came in (formatting is not a tracked change, so nothing else could give the look back to a reject). One the
  // author had inserted goes without a trace, and what stood before it is of the next paragraph now: with its own look if
  // something of it was there before the author's insertions, else that of the mark that follows.
  /** the first paragraph since the last mark that was kept */
  let from = B.slice(0, p).filter((t) => t.b).length
  const origOf = (q: Paragraph) => q.orig ?? (q.pid === (q.from ?? q.pid) ? [q.pid!] : [])
  /** the paragraph that says how one ending in the mark of `before[k]` looks, the marks from `from` on having gone */
  const owner = (k: number): Paragraph => {
    const ended = before[k]
    // (a part after a page break is of the paragraph of the part before it)
    const first = before.slice(from, k).find((q) => !added(q) && q.pid !== ended.pid)
    // (what came in may be written as that paragraph already)
    let was = first && !out.some((q) => q.pid === first.pid) ? { ...first, orig: [...origOf(first), ...origOf(ended)] } : ended
    // (whether a page starts there is said by the first: Enter at the start of a paragraph leaves the break above)
    const lead = before[from]
    if (lead && lead !== was && out[out.length - 1]?.end?.k !== 'ins' && added(lead) && !lead.br && !opening && !!lead.pb !== !!was.pb) was = { ...was, pb: lead.pb, pd: { ...was.pd, pageBreak: !!lead.pb }, edited: true }
    return was
  }
  /** the paragraph the removal ends in */
  const lastOut = B.slice(0, B.length - s).filter((t) => t.b).length
  let j = 0
  const putKept = () => {
    for (const t of kept) {
      if (isText(t)) {
        toks.push(t)
        continue
      }
      const was = owner(t.of)
      from = t.of + 1
      // (what came in stands in this one: it is the paragraph the edit has it in)
      const typed = leads && next[j].pid !== was.pid && !out.some((q) => q.pid === next[j].pid)
      // (the second half of a split does not start a page, and a reject of the mark before takes that from the first)
      const second = out[out.length - 1]?.end?.k === 'ins' ? { pb: next[j].pb, pd: { ...was.pd, pageBreak: next[j].pd?.pageBreak } } : {}
      const shell = typed ? { ...was, pid: next[j].pid, from: was.from ?? was.pid, orig: next[j].orig, ...second } : was
      close(shell, t.part ? undefined : t.tc)
      after = before[t.of + 1]
      const br = t.part ? after.br : undefined
      // (a page break that is kept as deleted is marked so)
      opening = br && br.tc !== t.tc ? { ...br, tc: t.tc } : br
    }
  }
  const closeNext = (end: TrackMark | undefined, tail = false) => {
    // (the paragraph the edit ends in, where marks before it went, has its own mark still: see above)
    const theirs = tail && lastOut > from && before[lastOut] ? owner(lastOut) : undefined
    const shell = after ?? next[j]
    close(theirs && theirs.pid !== next[j].pid && !out.some((q) => q.pid === theirs.pid) ? theirs : shell, end)
    if (tail) from = before.length
    after = undefined
    j++
    opening = next[j]?.br
  }
  // A field's marks and instruction stay in a range that takes only text of the field (see `staying`): what is struck
  // out stays on the side of each that it was on, not all of it before them
  const anchors = new Set<Inline>(removed.flatMap((t) => (isText(t) && t.run.t === 'shape' && !t.run.w && !t.run.h && back.has(t.run) ? [t.run] : [])))
  let between: Char[][] | undefined
  if (anchors.size && !stays.some((t) => t.b)) {
    between = [[]]
    for (const t of removed) {
      if (!isText(t)) continue
      if (anchors.has(t.run)) between.push([])
      else if (stays.includes(t)) between[between.length - 1].push({ ...t, tc: struckOut(t) })
    }
  }
  let passed = 0
  N.forEach((t, i) => {
    if (between && i === p) toks.push(...between[0])
    if (!between && i === at) putKept()
    const incoming = i >= p && i < N.length - s
    if (!isText(t)) closeNext(marks && incoming && !t.part ? ins : next[j].end, i >= at && !incoming)
    // (text that is deleted already is not made new)
    else toks.push(incoming && !t.obj && t.tc?.k !== 'del' ? { ...t, tc: ins } : t)
    if (between && incoming && isText(t) && anchors.has(t.run)) toks.push(...(between[++passed] ?? []))
  })
  if (!between && at >= N.length) putKept()
  closeNext(next[j].end, true)
  // (a part after a page break is of the paragraph of the part before it, whichever that one is now)
  for (let k = 1; k < out.length; k++) {
    const q = out[k]
    if (q.br && q.pid !== out[k - 1].pid) out[k] = { ...q, pid: out[k - 1].pid, from: q.from ?? q.pid, edited: true }
  }

  // the caret: after the kept text when it was past the removal (typing over a selection, Delete), else where it was
  // (a note's reference and its mark are one place: Delete before the two, or in the mark, is at the start as well)
  const fwd =
    !!selBefore &&
    selBefore.a.pa === selBefore.f.pa &&
    selBefore.a.o === selBefore.f.o &&
    (ga === p || (ga !== undefined && ga < B.length - s && (marked(B[p]) || (ga === p - 1 && marked(B[ga])))))
  const lens = out.map((q) => plen(q.runs as RRun[]))
  const move = (pos: Sel['a']) => {
    const g = globalOf(next, pa0, pos.pa, pos.o)
    if (g === undefined) return pos
    return localOf(lens, pa0, (leads ? g > at : g > p || (g === p && fwd)) ? g + kept.length : g)
  }
  return { next: out, sel: { a: move(sel.a), f: move(sel.f) } }
}

/** runs [a, b) with their changes accepted (inserted text stays, deleted text goes) or rejected (the other way round) */
export function resolveRuns(runs: Inline[], a: number, b: number, accept: boolean): Inline[] {
  const [l, rest] = splitRuns(runs as RRun[], a)
  const [mid, r] = splitRuns(rest, b - a)
  const kept = (mid as Inline[]).flatMap((x) => {
    // (the changes of a field's other runs go with it: it is written anew, see `Inline.other`)
    const { tc, other, sides, ...plain } = x as Inline & { other?: TrackMark; sides?: [string, string] }
    if (!tc && !other) return [x]
    // (and what is left of its result is what that side had)
    return tc && goesWith(tc, accept) ? [] : [{ ...plain, ...(sides ? { result: sides[accept ? 0 : 1] } : {}) } as Inline]
  })
  return normalize([...l, ...kept, ...r] as RRun[]) as Inline[]
}

/**
 * The page breaks between `paras` (parts of one paragraph, one after the other) accepted or rejected: one that goes
 * joins the parts beside it, one that stays loses its mark.
 */
export function resolveBreaks(paras: Paragraph[], accept: boolean, chosen: (p: Paragraph) => boolean = () => true): Paragraph[] {
  const out: Paragraph[] = []
  for (const p of paras) {
    const tc = p.br?.tc
    const last = out[out.length - 1]
    if (!tc || !last || last.pid !== p.pid || !chosen(p)) out.push(p)
    else if (goesWith(tc, accept)) out[out.length - 1] = { ...last, runs: normalize([...last.runs, ...p.runs] as RRun[]) as Inline[], edited: true, ...(p.end || last.end ? { end: p.end } : {}) }
    else {
      const { tc: _tc, ...br } = p.br!
      out.push({ ...p, br, edited: true })
    }
  }
  return out
}

/**
 * [start, end) of the places in `runs` that read `q` without the text marked as deleted, at most `max` of them. One may
 * go across such text, which is then inside its range.
 */
export function findLive(runs: Inline[], q: string, max: number, search: (text: string, q: string, max: number) => [number, number][] = findAll): [number, number][] {
  const live = runs.filter((r) => r.tc?.k !== 'del')
  const found = search(runsText(live as RRun[]), q, max)
  if (live.length === runs.length || !found.length) return found
  /** where the pieces of that text start in it, and in the paragraph */
  const pieces: [number, number][] = []
  let [n, o] = [0, 0]
  for (const r of runs) {
    if (r.tc?.k !== 'del') {
      pieces.push([n, o])
      n += rlen(r as RRun)
    }
    o += rlen(r as RRun)
  }
  // (asked for from left to right)
  let k = 0
  const at = (i: number) => {
    while (k + 1 < pieces.length && pieces[k + 1][0] <= i) k++
    return pieces[k][1] + i - pieces[k][0]
  }
  return found.map(([a, b]) => [at(a), at(b - 1) + 1])
}

/**
 * Whether the paragraph at `i` of the blocks of one container goes altogether once its changes are accepted: a whole line
 * was deleted. Nothing of its text is left (or it had none); it is a paragraph of its own (not cut by a page break); and what was deleted does not go on into the text of the next one that stays
 * (a selection that ends inside a paragraph leaves what the edit leaves with tracking off: the first one's look).
 * Decided from all the blocks: a part of them does not tell. (And from nothing that accepting another change takes away,
 * such as the mark before it: one at a time gives what all at once does.)
 */
export function wholeDeleted(blocks: readonly Block[], i: number): boolean {
  const struck = (b: Block | undefined): b is Paragraph => b?.t === 'p' && b.runs.every((r) => r.tc?.k === 'del')
  const p = blocks[i]
  if (!struck(p)) return false
  const before = blocks[i - 1]
  if (before?.t === 'p' && p.pid !== undefined && before.pid === p.pid) return false
  if (p.pid !== undefined && (blocks[i + 1] as Paragraph | undefined)?.pid === p.pid) return false
  let j = i + 1
  while (struck(blocks[j]) && (blocks[j] as Paragraph).end?.k === 'del') j++
  const next = blocks[j]
  return !(next?.t === 'p' && next.runs[0]?.tc?.k === 'del')
}

/** whether nothing of a paragraph, or of a part of one, was there before what was inserted */
const added = (p: Paragraph) => p.runs.every((r) => r.tc?.k === 'ins') && (!p.br || p.br.tc?.k === 'ins')

/**
 * The changes of the paragraph marks of paragraphs of one container accepted or rejected, those `chosen` (`paras` holds
 * every part of each of its paragraphs). Where a mark goes, its paragraph joins the one after it (`join`) and keeps its
 * look, as an edit that joins two does. The look of the one after is the one that stays instead:
 * - an inserted mark rejected, when nothing of its paragraph was there before: the heading typed on a new line above a
 *   paragraph goes, and leaves that one as it was. (But whether a page starts there is said by the first: Enter at the
 *   start of a paragraph leaves the break on the line it made.)
 * - a deletion accepted of a whole line (`gone`, see `wholeDeleted`).
 * Where a mark stays, it loses the change. A mark with no paragraph after it here (a table, the end) stays, but for
 * one `mayGo` names.
 */
export function resolveMarks(paras: Paragraph[], chosen: (i: number) => boolean, accept: boolean, join: (a: Paragraph, b: Paragraph, runs: Inline[]) => Paragraph, gone: (i: number) => boolean, mayGo = false): Paragraph[] {
  const out: Paragraph[] = []
  /** the parts before a page break of a paragraph whose other parts are now of another one */
  const moved = new Map<number, Paragraph>()
  for (let i = paras.length - 1; i >= 0; i--) {
    let p = paras[i]
    const to = p.pid === undefined ? undefined : moved.get(p.pid)
    if (to) p = { ...p, pid: to.pid, from: to.from ?? to.pid, edited: true }
    if (!p.end || !chosen(i)) {
      out.unshift(p)
      continue
    }
    const b = out[0]
    // (rejected with nothing left before it, where nothing has to stay: the paragraph goes, see `mayGo`)
    if (!b && mayGo && !accept && p.end.k === 'ins' && goesWith(p.end, accept) && !p.br && !p.runs.length && !p.holds && !p.bm?.length) continue
    if (!b || !goesWith(p.end, accept)) {
      out.unshift({ ...p, end: undefined, edited: true })
      continue
    }
    const joined = join(p, b, normalize([...p.runs, ...b.runs] as RRun[]) as Inline[])
    const yields = accept
      ? // (a page break made here stays with the paragraph it was made before)
        gone(i) && !b.pd?.pageBreak
      : paras.every((q) => q.pid !== paras[i].pid || added(q)) && out.some((q) => q.pid === b.pid && !added(q))
    if (!yields) out[0] = joined
    else {
      out[0] = { ...b, runs: joined.runs, orig: joined.orig, br: p.br, edited: true }
      if (!accept && !p.br && !!p.pb !== !!b.pb) out[0] = { ...out[0], pb: p.pb, pd: { ...out[0].pd, pageBreak: !!p.pb } }
      if (p.pid !== undefined && p.pid !== b.pid) moved.set(p.pid, out[0])
    }
    const pid = out[0].pid
    for (let k = 1; k < out.length && out[k].pid === b.pid; k++) out[k] = { ...out[k], pid, from: out[0].from ?? pid, edited: true }
  }
  return out
}

export const hasChanges = (p: Paragraph) => !!p.br?.tc || !!p.end || p.runs.some((r) => !!markOf(r))

/** the change a run is shown to have: its own, else that of a field's other runs */
const markOf = (r: Inline): TrackMark | undefined => r.tc ?? (r.t === 'field' ? r.other : undefined)

/**
 * [start, end) of each run of tracked change in a paragraph. `brk`: the page break before this part of it, a change of
 * its own at the start (no characters: the caret stands on it). `mark`: the paragraph mark, after the last character.
 */
export function changeSpans(p: Paragraph): { a: number; b: number; tc: TrackMark; brk?: true; mark?: true }[] {
  const out: { a: number; b: number; tc: TrackMark; brk?: true; mark?: true }[] = p.br?.tc ? [{ a: 0, b: 0, tc: p.br.tc, brk: true }] : []
  let o = 0
  for (const r of p.runs) {
    const n = r.t === 'text' ? r.text.length : 1
    const tc = markOf(r)
    if (tc) {
      const last = out[out.length - 1]
      if (last && !last.brk && last.b === o && last.tc.k === tc.k && last.tc.author === tc.author) last.b = o + n
      else out.push({ a: o, b: o + n, tc })
    }
    o += n
  }
  if (p.end) out.push({ a: o, b: o, tc: p.end, mark: true })
  return out
}
