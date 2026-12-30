/**
 * Main-thread DOCX editing host: owns undo history and paragraph mutations,
 * mirrors every change to the worker (which regenerates the XML).
 */
import { flushSync } from 'react-dom'
import { tally, type Count } from './count'
import { isoOf, wallTime } from '../../../../core/src/ooxml/comments'
import { awayWords, webAddress } from '../../../../core/src/graphics/linked-image'
import { fileTable, markedAs, paraSpec, sectAfter, tableSpec } from '../../../../word/src/spec'
import { saidSpace } from '../../../../word/src/spacing'
import { everyScript, wholeLook } from '../../../../word/src/text/scripts'
import { mirrored } from '../../../../word/src/styles'
import { turnedSize } from '../../../../word/src/drawing/shapes'
import { cellRoom, columnWidths } from '../../../../word/src/tables/table-fit'
import type {
  Block, BlockPlace, CanonStyle, EditOp, EditResult, HeaderFooters, HFSet, HFSetResult, Inline, PageSet, PageSetResult, PageSetup, Paragraph, ParaDirty, ParaSpec, ParaStyle, RunSet, RunStyle, SectSetups, StyleInfo, StyleLook, Table,
  TableCell, TableOp, TrackMark,
} from '../../../../word/src/types'
import { LINK_LOOK } from '../../../../word/src/types'
import { cssFont } from '../../../../core/src/font/families'
import { SAVES_SOURCE } from '../../core/plain'
import { typedHref, type TextLink } from '../../../../core/src/utils/url'
import { titleMarks } from '../../core/markdown/titles'
import type { DocumentClient } from '../../core/worker/client'
import { officePicture, PictureError } from '../edit/picture'
import { holdsParas, lookOver, lookTyped, opDelete, opInsert, opInsertRuns, ordered, planAt, RichInput, typedOver, type NoteMark, type ReplaceOpts, type RichHost } from '../edit/input'
import { htmlToParas, isPartOfPara, type PastedCell, type PastedPara, type Pictures } from '../../core/html'
import { docxBodyHtml, docxToText, type Copied } from '../file/text'
import { dressTable, isHidden, withoutHidden } from '../../../../word/src/tables/table-look'
import { Clipboard, eachRun, held, onceKey, type Clip } from './own-clipboard'
import { GONE, OBJECT, retyped, TAKEN, typedLinks } from './autoformat'
import { pictureKey } from './own-pictures'
import { blankPara, cellsIn, columnsIn, deleteCol, deleteRow, distributeCols, fillCells, gridOf, insertCol, insertRow, mergeCells, newRowAt, newTable, notElsewhere, patchCells, placedCells, rectOf, sameBlock, setBorders, shareWidth, tableFromRows, tableOfCells, unmergeCell, type BorderPreset, type CellRect } from './tables'
import type { WordImage } from '../controller'
import { changeSpans, findLive, hasChanges, resolveBreaks, resolveMarks, resolveRuns, trackEdit, wholeDeleted } from './track'
import { keepCells, mergedInto } from './cells'
import type { Lines } from './paginate'
import { eachParagraph, type Story } from './walk'
import { gone, goneRow } from '../../../../word/src/hidden'
import { withMarkers, withNotes, markerIn } from './markers'
import { collapsed, deadFields, deleteRange, formatRange, formatted, insertText, linkOf, linkOver, linkSpan, mapRange, markRange, marksAt, normalize, outOfInstruction, outOfLink, placeAfter, plen, rebaseRuns, replacedAlike, rlen, runAt, runsText, shiftPa, sliceRuns, splitRuns, staying, standsAt, stillIn, textDiff, type Pos, type RRun, type Sel, unlinked, untaken } from '../edit/rich'

/** a place in a paragraph that survives edits elsewhere: paragraph id, page-break part, offset */
export interface ParaPos {
  pid: number
  k: number
  o: number
}

/** what a new comment would cover */
export interface CommentRange {
  a: ParaPos
  f: ParaPos
  /** the text covered */
  quote: string
}

/** the paragraphs a comment being written is in, as they read when its range was taken */
export type CommentParas = { pid: number; k: number; text: string }[]

/**
 * Whether those paragraphs are untouched: the same ones, one after the other, each reading the same. `now` finds one
 * in the document as it is. Nothing is inferred from a text that changed: other text can look like the commented words.
 */
export function untouched(
  was: CommentParas,
  now: (pid: number, k: number) => { pa: string; text: string } | undefined,
  follows: (a: string, b: string) => boolean = (a, b) => b === shiftPa(a, 1),
): boolean {
  let last = ''
  return was.every((w, i) => {
    const p = now(w.pid, w.k)
    if (!p || p.text !== w.text || (i && !follows(last, p.pa))) return false
    last = p.pa
    return true
  })
}

/** where a comment thread is in the document */
export interface CommentPlace {
  /** first paragraph (block address) holding its text, and the offset there */
  pa: string
  o: number
  /** the text it covers (paragraphs joined by spaces), shortened */
  quote: string
  /** where it is, when not in the body's own text */
  where?: 'textbox' | Story['kind']
  /** the header, footer or note that holds it (`pa` is then "") */
  story?: Story
}

const QUOTE_MAX = 200
const WORD = /[\p{L}\p{N}_'’-]/u

export interface DocState {
  blocks: Block[]
  heights: WeakMap<Block, number>
  /** where the lines of a measured paragraph / the rows of a measured table are (where pages can cut them) */
  lines?: WeakMap<Block, Lines>
  dirty: Set<Block>
  /** leading blocks measured at least once */
  frontier: number
}

interface Entry {
  pas: string[]
  before: Paragraph[]
  after: Paragraph[]
  /** top-level block replacement (tables) */
  blocks?: { bi: number; before: Block[]; after: Block[] }
  selBefore: Sel
  selAfter: Sel
  label: string
  t: number
  /** the paragraph style this entry gave another look ("update style to match"), and the looks to go back and forth */
  style?: { id: string; undo: StyleLook; redo: StyleLook }
  /** a page setup change, and the changes to go back and forth */
  page?: { undo: PageSet; redo: PageSet }
  /** a header / footer change */
  hf?: { undo: HFSet; redo: HFSet }
  /** several entries made by one command (accept / reject all), undone and redone together */
  group?: Entry[]
  /** when the entry was last applied (made, undone or redone): see `DocxEditor.tick` */
  at?: number
  /** when it was made, by the same count */
  made?: number
  /** the text a change of top-level blocks moved from one paragraph to another */
  moved?: Moved
  /** see `ReplaceOpts.keep` (typing gone on with: of all of it) */
  keep?: [head: number, tail: number]
  /** paragraphs a page break cuts: which part of its paragraph the first one is (none: the first) */
  part?: number
  /**
   * The entry was applied without some of its blocks, which a collaborator's edit holds (see `DocxEditor.coming`): the
   * entry with them, and those blocks as they stood. `rest`: the last of those it brings back is one of them, and these
   * are its parts after a page break that the entry did not take away (they are in no list of the entry)
   */
  whole?: Entry
  held?: Block[]
  rest?: Paragraph[]
}

/** what an undo or redo puts in the document, what it would without the blocks `held` there (see `DocxEditor.coming`) */
interface Coming<T extends Block> {
  list: T[]
  all: T[]
  held: Block[]
  /** top-level blocks of `list` that never left the document and stand elsewhere: the entry has them, they are not put in again */
  stayed: Set<Block>
}

export interface FormatState {
  b: boolean
  i: boolean
  u: boolean
  strike: boolean
  color?: string
  hl?: string
  sz?: number
  font?: string
  align?: string
  style?: string
  lst?: 'bullet' | 'number'
  line?: number
  /** space before and after the paragraph, in pt */
  before?: number
  after?: number
  va?: 'sup' | 'sub'
  link?: string
  /** caret inside a table cell */
  inTable: boolean
  /** edits are tracked; the caret / selection touches a tracked change */
  tracking?: boolean
  inChange?: boolean
  /** table cells the selection covers (more than one: they can be merged); the caret's cell is merged */
  cells?: { n: number; merged: boolean; shd?: string; vAlign?: string }
  /** a single image is selected */
  /** `w`, `h`: along the picture's own sides; `rot`: its turn, degrees clockwise */
  img?: { w: number; h: number; alt?: string; target: string; pa: string; o: number; held?: 'group' | 'canvas' | 'vmlGroup'; rot?: number }
  canUndo: boolean
  canRedo: boolean
}

type Marks = Pick<FormatState, 'b' | 'i' | 'u' | 'strike' | 'va'>
const marksOf = (s: RunStyle): Marks => ({ b: !!s.b, i: !!s.i, u: !!s.u && s.u !== 'none', strike: !!s.strike, va: s.va })
/** whether a run shows a glyph: a column break or an alignment tab kept whole does not */
const showsText = (x: RRun) => x.t === 'field' || /[^\s\u00ad\u200b-\u200f\u2060\ufeff]/.test(x.text ?? '') || (x.t === 'text' && !!x.text)

const path = (pa: string) => pa.split('.').map(Number)

/** the answers to several writes as one, the later over the earlier */
export const together = (answers: EditResult[]): EditResult =>
  answers.reduce(
    (all, x) => ({ ...all, ...x, blocks: Object.assign(all.blocks, x.blocks), markers: Object.assign(all.markers, x.markers), ...(all.notes || x.notes ? { notes: { ...all.notes, ...x.notes } } : {}) }),
    { blocks: {}, markers: {} } as EditResult,
  )

/**
 * The result of a field worked out again per page (`fld`) is that while the field's marks are round it: of a copy that
 * has none (a part of the field), it is text.
 */
function unfield(blocks: Block[]) {
  let open = 0
  eachRun(blocks, (r) => {
    for (const c of (r as RRun).fc ?? '') open += c === 'b' ? 1 : c === 'e' ? -1 : 0
    if (r.t === 'text' && r.fld && open <= 0) {
      delete r.fld
      delete r.fn
    }
  })
}

/** the address `pa` with its block `n` further */
const shiftPaBlock = (pa: string, n: number) => pa.replace(/^\d+/, (bi) => String(Number(bi) + n))

/** the ids of the paragraphs of a table's cells */
const pidsIn = (b: Block | undefined): number[] =>
  b?.t !== 'tbl' ? [] : b.rows.flatMap((r) => r.cells.flatMap((c) => c.blocks.flatMap((x) => (x.t === 'p' && x.pid !== undefined ? [x.pid] : pidsIn(x)))))

/** edits that are not the author's own typing: never turned into tracked changes */
const UNTRACKED = new Set(['undo', 'redo', 'collab', 'accept', 'reject', 'restore', 'unlink'])

const sliceRunsOf = (p: Paragraph, a: number, b: number) => splitRuns(splitRuns(p.runs as RRun[], b)[0], a)[1] as Inline[]

/** the properties "update style to match" moves from the text into the style */
const RUN_LOOK = ['b', 'i', 'u', 'strike', 'color', 'sz', 'font'] as const
const PARA_LOOK = ['align', 'line', 'before', 'after'] as const

/** a run's look, property by property, in the form two runs are compared in */
const runLook = (s: RunStyle | undefined) => ({
  b: !!s?.b,
  i: !!s?.i,
  u: s?.u && s.u !== 'none' ? s.u : 'none',
  strike: !!s?.strike,
  color: s?.color ?? 'auto',
  sz: s?.sz,
  font: s?.font,
})

const paraLook = (ps: ParaStyle) => ({
  // as a style says it: start or end of the line, not a side of the page
  align: mirrored(ps.align, ps.bidi) ?? 'left',
  // a multiple of the line height only: fixed heights are not part of the look taken over
  line: !ps.lineRule || ps.lineRule === 'auto' ? (ps.line ?? 1) : undefined,
  before: saidSpace(ps).before ?? 0,
  after: saidSpace(ps).after ?? 0,
})

/**
 * The indents and spacing of a paragraph as the Paragraph dialog has them, in pt. `left` and `right` are sides of the
 * page. As in Word, the indent at the start is that of the line furthest out: a hanging indent (`first` below zero)
 * puts the other lines further in from there.
 */
export interface ParaShape {
  before: number
  after: number
  left: number
  right: number
  first: number
  line: number
  rule: 'auto' | 'exact' | 'atLeast'
}

/** what automatic spacing (w:beforeAutospacing, w:afterAutospacing) is shown as, pt */
const AUTO_SPACE = 14
/** (where automatic spacing is kept apart from the number beside it, which does not count then) */
type AutoSpaced = ParaStyle & { beforeAuto?: boolean; afterAuto?: boolean }

const shapeOf = ({ ps }: { ps: AutoSpaced }): ParaShape => {
  const first = ps.indFirst ?? 0
  const start = (ps.indL ?? 0) + Math.min(0, first)
  const end = ps.indR ?? 0
  const rule = ps.lineRule === 'exact' || ps.lineRule === 'atLeast' ? ps.lineRule : 'auto'
  return { before: ps.beforeAuto ? AUTO_SPACE : (ps.before ?? 0), after: ps.afterAuto ? AUTO_SPACE : (ps.after ?? 0), left: ps.bidi ? end : start, right: ps.bidi ? start : end, first, line: ps.line ?? (rule === 'auto' ? 1 : 12), rule }
}

/** what `set` changes in `p`: nothing of what it has already (to the twentieth of a point a file counts in) */
function shaped(p: Paragraph, set: Partial<ParaShape>): ParaDirty {
  const was = shapeOf(p)
  const now = { ...was, ...set }
  const pd: ParaDirty = {}
  const other = (a: number, b: number, unit = 20) => Math.round(a * unit) !== Math.round(b * unit)
  if (other(now.before, was.before)) pd.before = now.before
  if (other(now.after, was.after)) pd.after = now.after
  if (now.rule !== was.rule || other(now.line, was.line, now.rule === 'auto' ? 240 : 20)) {
    pd.line = now.line
    pd.lineRule = now.rule === 'auto' ? undefined : now.rule
  }
  if (other(now.first, was.first)) pd.indFirst = now.first
  const [start, end] = p.ps.bidi ? [now.right, now.left] : [now.left, now.right]
  // (below zero where the file has it so, and the line furthest out stays where it is)
  const indL = start - Math.min(0, now.first)
  if ((set.first !== undefined || set[p.ps.bidi ? 'right' : 'left'] !== undefined) && other(indL, p.ps.indL ?? 0)) pd.indL = indL
  if (other(end, p.ps.indR ?? 0)) pd.indR = end
  return pd
}

/** the space "Add space before" and "Add space after" give, in pt */
const ADDED_SPACE = 12

/** the look of each character of a paragraph (an object counts as one) */
const charLooks = (p: Paragraph) => p.runs.flatMap((r) => (r.t === 'text' ? Array<string>(r.text.length).fill(JSON.stringify(runLook(r.s))) : ['']))

/** the font a CSS stack starts with */
const firstFont = (css: string | undefined) => (css ? (/^\s*"?([^",]+)/.exec(css)?.[1] ?? css) : undefined)

/**
 * `was` with the look of `now`: the same paragraph converted again after its style changed. Content, source
 * references and the user's own formatting stay those of `was`; null when the two do not hold the same content.
 */
function reskin(was: Paragraph, now: Paragraph): Paragraph | null {
  if (runsText(was.runs as RRun[]) !== runsText(now.runs as RRun[])) return null
  const runs: Inline[] = []
  let j = 0
  let o = 0
  // the run of `now` at the position reached (text runs already used up are passed)
  const at = () => {
    for (let n = now.runs[j]; n && n.t === 'text' && o >= n.text.length; n = now.runs[j]) {
      j++
      o = 0
    }
    return now.runs[j]
  }
  for (const w of was.runs) {
    if (w.t !== 'text') {
      const n = at()
      if (!n || n.t !== w.t) return null
      runs.push(w.t === 'box' && n.t === 'box' ? { ...w, blocks: n.blocks } : (w.t === 'field' || w.t === 'ref') && 's' in n ? { ...w, s: n.s } : w)
      j++
      o = 0
      continue
    }
    for (let rest = w.text; rest; ) {
      const n = at()
      if (!n || n.t !== 'text') return null
      const take = Math.min(rest.length, n.text.length - o)
      runs.push({ ...w, text: rest.slice(0, take), s: n.s })
      rest = rest.slice(take)
      o += take
    }
  }
  const marker = was.marker && now.marker ? { ...was.marker, s: now.marker.s } : was.marker
  return { ...was, ps: now.ps, runs: normalize(runs as RRun[]) as Inline[], markSz: now.markSz, markFont: now.markFont, marker, caret: now.caret }
}

/** selection recorded around address `from`, re-based onto `to` (same container) */
function moveSel(sel: Sel, from: string, to: string): Sel {
  if (from === to) return sel
  const dir = (pa: string) => pa.replace(/\.?\d+$/, '')
  const d = Number(to.split('.').pop()) - Number(from.split('.').pop())
  const mv = (p: Sel['a']) => (dir(p.pa) === dir(from) ? { ...p, pa: dir(to) ? `${dir(to)}.${Number(p.pa.split('.').pop()) + d}` : String(Number(p.pa.split('.').pop()) + d) } : p)
  return { a: mv(sel.a), f: mv(sel.f) }
}

/** paragraph in the cells of these tables → what it holds: its text, and its pictures and other objects */
const heldIn = (blocks: Block[]): Map<number, { text: string; objects: string }> => {
  const out = new Map<number, { text: string; objects: string }>()
  const add = (b: Block, cell: boolean) => {
    if (b.t === 'tbl') for (const r of b.rows) for (const c of r.cells) for (const x of c.blocks) add(x, true)
    else if (cell && b.t === 'p' && b.pid !== undefined) {
      // (a page break cuts a paragraph into parts of one id)
      const had = out.get(b.pid)
      out.set(b.pid, { text: (had?.text ?? '') + runsText(b.runs as RRun[]), objects: (had?.objects ?? '') + JSON.stringify(b.runs.filter((r) => r.t !== 'text')) })
    }
  }
  for (const b of blocks) add(b, false)
  return out
}

const samePara = (b: Block | undefined, p: Paragraph) => b?.t === 'p' && b.pid === p.pid
/** whether an edit of `before` left `p` without content: it had some, or is new */
const emptiedBy = (before: Paragraph[], p: Paragraph) => before.every((b) => b.pid !== p.pid || b.runs.length > 0)

/** `p`, which has nothing in it, with the look kept for its text (`caret`) as that of its mark: saved with it, and what the empty line is measured by */
function marked(p: Paragraph): Paragraph {
  if (p.caret?.t !== 'text') return p
  const { src, d } = p.caret
  const s = wholeLook(p.caret.s ?? {})
  const { bare } = p.pd?.mark ?? {}
  const mark: ParaDirty['mark'] = bare || src || d ? { ...(bare ? { bare } : {}), ...(src ? { src } : {}), ...(d ? { set: d } : {}) } : undefined
  const same = JSON.stringify(mark) === JSON.stringify(p.pd?.mark)
  return { ...p, markSz: s.sz ?? p.markSz, markFont: s.font ?? p.markFont, ...(same ? {} : { pd: { ...p.pd, mark } }) }
}

/** the text of paragraphs, or of the parts of one a page break cuts, one after the other */
const linesOf = (ps: Block[]) => ps.map((p) => (p.t === 'p' ? runsText(p.runs as RRun[]) : '')).join('\n')

/** the text a paragraph held, and which of its characters one that came back (or the edit that brought it) has */
export interface Known {
  text: string
  had: boolean[]
}

/** when a paragraph came back without all of its text (which: when that is known) */
type Lost = { t: number } & Partial<Known>

/** see `replacedAlike`; not known what the edit left in place: as the texts tell */
const overAlike = (before: Paragraph[], next: Paragraph[], keep: [number, number] | undefined) => !!keep && replacedAlike(linesOf(before), linesOf(next), Math.max(keep[0], 0), Math.max(keep[1], 0))

/** `keep` for an undo or redo of `e` that is not of just its paragraphs: not known (below 0), when the edit replaced more than they tell */
const overAll = (e: Entry): [number, number] | undefined => (overAlike(e.before, e.after, e.keep) ? [-1, -1] : undefined)

/** whether two paragraphs hold the same: text, the user's own formatting, links, comments, tracked changes */
const sameContent = (a: Paragraph, b: Paragraph) => {
  const said = (p: Paragraph) => JSON.stringify([p.pd, p.br?.tc, p.end, p.runs.map((r) => (r.t === 'text' ? [r.text, r.d, r.lk, r.cm, r.tc] : r.t))])
  return said(a) === said(b)
}

/** lines of a paragraph whose text went from `a` to `b`: the lines starting after the change move with the text */
function shifted(l: Lines, a: string, b: string): Lines {
  if (!l.at) return { ys: l.ys }
  let pre = 0
  while (pre < a.length && pre < b.length && a[pre] === b[pre]) pre++
  let suf = 0
  while (suf < a.length - pre && suf < b.length - pre && a[a.length - 1 - suf] === b[b.length - 1 - suf]) suf++
  const at = l.at.map((x) => (x === undefined || x <= pre ? x : x >= a.length - suf ? x + b.length - a.length : pre))
  for (let k = 1; k < at.length; k++) if (at[k] === undefined || at[k]! <= at[k - 1]! || at[k]! >= b.length) return { ys: l.ys }
  return { ys: l.ys, at }
}

/**
 * A change of top-level blocks that joins paragraphs, or splits one: the text of `from`, one after the other, is what `to`
 * has, but for one range taken out or put in. `slack`: how many characters before the place `textDiff` gives that is
 * (equal characters stand next to it).
 */
export interface Moved {
  from: number[]
  to: number[]
  slack: number
}

/**
 * a model change: contiguous paragraphs replaced (`over`: more of them than their texts tell, see `replacedAlike`;
 * `keep`: see `ReplaceOpts.keep`), or top-level blocks replaced (`moved`: with text that went from one paragraph to
 * another)
 */
export type DocxCommit = { kind: 'paras'; before: Paragraph[]; next: Paragraph[]; over?: boolean; keep?: [head: number, tail: number] } | { kind: 'blocks'; bi: number; before: Block[]; next: Block[]; moved?: Moved }

/**
 * The list a paragraph is in: what the last edit of it asks for (`pd.list`) while the worker has not said yet what the
 * paragraph became (`lst` comes with its answer, later), else what the document says. A key coming right after
 * "Bulleted list" or an Enter acts on the paragraph as it is being made, not as it was.
 */
const listOf = (p: Paragraph | undefined): 'bullet' | 'number' | undefined => (!p ? undefined : p.pd?.list !== undefined ? (p.pd.list === 'none' ? undefined : p.pd.list) : p.lst)
const levelOf = (p: Paragraph): number => p.pd?.ilvl ?? p.ilvl ?? 0

/**
 * The changes of `p` given the style `style`: that one says whether a page starts at the paragraph. "No page break"
 * (`pageBreak: false`, as the second half of a split has it) was said of the style it had.
 */
const restyled = (p: Paragraph, style: string): ParaDirty => ({ ...p.pd, style, ...(p.pd?.pageBreak === false && style !== p.sid ? { pageBreak: null } : {}) })

/** the direct formatting of text a link is put on: one taken off it before is not to be taken off this one */
function withLink(d: object | undefined, look: RunSet): RunSet {
  const { link: _off, ...rest } = (d ?? {}) as RunSet
  return { ...rest, ...look }
}

/** `r`, a text run, in the link `lk` to `href` */
const linked = (r: RRun, href: string, lk: string): RRun => ({ ...r, href, lk, s: { ...(r.s ?? {}), ...LINK_LOOK }, d: withLink(r.d, { ...LINK_LOOK }) })

/** the fonts of code, as a save of Markdown tells them */
const CODE_FONT = /courier|mono|consolas|menlo|fira code|source code/i

let imageSerial = 0

/** Literal matches use the same offset mapping for tracked deletions as the Find toolbar. */
function literalMatches(text: string, key: string): [number, number][] {
  const matches: [number, number][] = []
  for (let i = text.indexOf(key); i !== -1; i = text.indexOf(key, i + key.length)) matches.push([i, i + key.length])
  return matches
}

export class DocxEditor implements RichHost<Paragraph> {
  readonly input: RichInput
  private pendSel: Sel | null = null
  /** the caret the last edit asked for, until the view shows it (the input takes it as the selection meanwhile) */
  get pendingSel(): Sel | null {
    return this.pendSel
  }
  set pendingSel(sel: Sel | null) {
    this.pendSel = sel
    if (sel) this.input.expect(sel)
  }
  pendingNoRefocus = false
  styles: StyleInfo[] = []
  private history: Entry[] = []
  private future: Entry[] = []
  private pend: { s: Partial<RunStyle>; d: RunSet; at: { pa: string; o: number } } | null = null
  /** next id for new paragraphs / tables (a collaboration session gives each client its own range) */
  nextPid = 1_000_000_000
  private inflight = 0
  /** paragraphs whose look on screen may be behind their style / list: a conversion was asked, none was applied yet */
  private stale = new Set<number>()
  /**
   * Counts the writes sent to the worker; paragraph id → the last write that carried the paragraph. An answer is about
   * the paragraphs as its write had them: one written again since is the later answer's (whatever else replaced the
   * paragraph object meanwhile: a marker, another conversion, the same object brought back by undo).
   */
  private writes = 0
  private writtenIn = new Map<number, number>()
  /** paragraph id → the last write that asked for its conversion (see `overtaken`) */
  private askedIn = new Map<number, number>()
  /** answers that came during an IME composition, applied when it ends */
  private held: { res: EditResult; seq: number; noRefocus: boolean; tid?: number }[] = []
  onState?: (s: FormatState | null) => void
  private stateSubs = new Set<(s: FormatState | null) => void>()
  /** hears the current formatting state, then every one `onState` does (the viewer's controller, beside the toolbar) */
  subscribeState(fn: (s: FormatState | null) => void): () => void {
    this.stateSubs.add(fn)
    fn(this.state())
    return () => {
      this.stateSubs.delete(fn)
    }
  }
  /** whether undo / redo can run, after every change of the selection or the document (the viewer's controller) */
  onHistory?: (canUndo: boolean, canRedo: boolean) => void
  /** image selection changed (overlay with resize handles) */
  onImage?: (img: FormatState['img'] | null) => void
  /** style list changed (a built-in style was added to the document, a style got another look) */
  onStyles?: (styles: StyleInfo[]) => void
  /** headers / footers were converted again (a style they use got another look) */
  onHeaders?: (h: HeaderFooters) => void
  shortcut?: (e: KeyboardEvent) => boolean
  onDirty?: () => void
  /** paint format: run formatting copied from the caret, applied to the next selection */
  painter: RunSet | null = null
  onPainter?: (on: boolean) => void
  /** pictures of a paste that only are an address, left out */
  onPicturesLeft?: (n: number) => void
  /** what is changed as it is typed: addresses to links, quotes, dashes and signs to those of the language `lang` (see autoformat.ts) */
  autoFormat: { links: boolean; typography: boolean; lang?: string } = { links: true, typography: false }
  /** every model change, after it was mirrored to the worker (collaboration hook) */
  onCommit?: (c: DocxCommit) => void

  constructor(
    private client: DocumentClient,
    private st: DocState,
    private changed: () => void,
  ) {
    this.input = new RichInput(this)
  }

  // ---------------------------------------------------------------- addressing

  private container(pa: string): { list: Block[]; at: number; cell?: [number, number, number] } | undefined {
    const p = path(pa)
    if (p.length === 1) return { list: this.st.blocks, at: p[0] }
    let list = this.st.blocks
    for (let i = 0; i < p.length - 1; i += 3) {
      const t = list[p[i]]
      const cell = t?.t === 'tbl' && t.rows[p[i + 1]]?.cells[p[i + 2]]
      if (!cell) return undefined
      list = cell.blocks
    }
    return { list, at: p[p.length - 1], cell: [p[0], p[1], p[2]] }
  }

  para(pa: string): Paragraph | undefined {
    const c = this.container(pa)
    const b = c?.list[c.at]
    return b && b.t === 'p' && b.pid !== undefined && !b.ro ? b : undefined
  }

  span(a: string, b: string): string[] | null {
    const pa = path(a)
    const pb = path(b)
    if (pa.length !== pb.length || pa.slice(0, -1).join('.') !== pb.slice(0, -1).join('.')) return null
    const out: string[] = []
    for (let i = pa[pa.length - 1]; i <= pb[pb.length - 1]; i++) {
      const addr = shiftPa(a, i - pa[pa.length - 1])
      if (!this.para(addr)) return null
      out.push(addr)
    }
    return out
  }

  /** a paragraph that takes no place; suggesting, an edit goes by what the file holds */
  unseen(pa: string): boolean {
    const c = this.container(pa)
    return !this.tracking && !!c && gone(c.list, c.at)
  }

  prev(pa: string) {
    const at = path(pa).pop()!
    const q = shiftPa(pa, -1)
    return at > 0 && this.para(q) ? q : undefined
  }

  next(pa: string) {
    const q = shiftPa(pa, 1)
    return this.para(q) ? q : undefined
  }

  cmp(a: string, b: string): number {
    const x = path(a)
    const y = path(b)
    for (let i = 0; i < Math.min(x.length, y.length); i++) if (x[i] !== y[i]) return x[i] - y[i]
    return x.length - y.length
  }

  /** where typing starts in a document just opened: the first paragraph outside tables, else the first in one */
  textStart(): Pos | undefined {
    const i = this.st.blocks.findIndex((_, i) => this.takesCaret(String(i)))
    const pa = i >= 0 ? String(i) : this.endPa(1)
    return pa === undefined ? undefined : { pa, o: 0 }
  }

  /** the whole document: from the first to the last editable paragraph, in the cell of a table that begins or ends it */
  all(): Sel | null {
    const a = this.endPa(1)
    const f = this.endPa(-1)
    if (a === undefined || f === undefined) return null
    return { a: { pa: a, o: 0 }, f: { pa: f, o: plen(this.para(f)!.runs as RRun[]) } }
  }

  /** the address of the first (`step` -1: the last) paragraph of the document that takes text */
  private endPa(step: 1 | -1): string | undefined {
    const { blocks } = this.st
    for (let i = step > 0 ? 0 : blocks.length - 1; i >= 0 && i < blocks.length; i += step) {
      if (this.takesCaret(String(i))) return String(i)
      const pa = this.cellPa(i, step)
      if (pa) return pa
    }
    return undefined
  }

  /** a paragraph the caret can be put into: one that takes text, and is there */
  private takesCaret(pa: string): boolean {
    const c = this.container(pa)
    if (!this.para(pa) || !c || gone(c.list, c.at)) return false
    // (a row that is not there, though each of its cells keeps a line)
    const [bi, ri] = path(pa)
    const t = this.st.blocks[bi]
    return t?.t !== 'tbl' || !goneRow(t, ri)
  }

  /** the address of the first (`step` -1: the last) paragraph that takes text in a cell of the table at block `bi`; not in a hidden row */
  private cellPa(bi: number, step: 1 | -1 = 1): string | undefined {
    const t = this.st.blocks[bi]
    if (t?.t !== 'tbl') return undefined
    const from = (n: number) => (step > 0 ? 0 : n - 1)
    for (let ri = from(t.rows.length); ri >= 0 && ri < t.rows.length; ri += step) {
      if (isHidden(t.rows[ri])) continue
      const { cells } = t.rows[ri]
      for (let ci = from(cells.length); ci >= 0 && ci < cells.length; ci += step) {
        const list = cells[ci].blocks
        for (let pi = from(list.length); pi >= 0 && pi < list.length; pi += step) if (this.takesCaret(`${bi}.${ri}.${ci}.${pi}`)) return `${bi}.${ri}.${ci}.${pi}`
      }
    }
    return undefined
  }

  /** whether `pa` is in a row of a table that is not on the page: a hidden one, or one with nothing but hidden text */
  private inHidden(pa: string): boolean {
    const [bi, ri] = path(pa)
    const t = this.st.blocks[bi]
    return ri !== undefined && t?.t === 'tbl' && !!t.rows[ri] && (isHidden(t.rows[ri]) || goneRow(t, ri))
  }

  /** whether `pa` is where the text of the table at block `bi` begins: the first paragraph of its first cell on the page */
  private startsTable(pa: string, bi: number): boolean {
    return pa.endsWith('.0') && pa === this.cellPa(bi)
  }

  /**
   * `pos`, or where the caret goes instead when that is in a hidden row of a table, or in no cell: what is typed has to be
   * seen. The merged cell over it (a row that such cells cover whole has none of its own), else the same column of the next
   * row that is shown, or of the one before; with none, the text after the table, or before it.
   */
  seen(pos: Pos): Pos {
    const [bi, ri, ci] = path(pos.pa)
    const t = this.st.blocks[bi]
    if (ri === undefined || t?.t !== 'tbl' || (t.rows[ri]?.cells[ci] && !this.inHidden(pos.pa))) return pos
    const { cells, at } = gridOf(t)
    const g = cells.find((c) => c.ri === ri && c.ci === ci)?.g ?? 0
    const rows = t.rows.flatMap((row, r) => (isHidden(row) || goneRow(t, r) ? [] : [r]))
    for (const r of [...rows.filter((r) => r >= ri), ...rows.filter((r) => r < ri).reverse()]) {
      const c = at(r, g) ?? cells.find((x) => x.ri === r)
      const pi = c ? c.cell.blocks.findIndex((_, i) => this.takesCaret(`${bi}.${c.ri}.${c.ci}.${i}`)) : -1
      if (pi >= 0) return { pa: `${bi}.${c!.ri}.${c!.ci}.${pi}`, o: 0 }
    }
    return this.beside(bi) ?? pos
  }

  /** where text goes on after block `bi`, else before it: a paragraph, or a cell of a table */
  private beside(bi: number): Pos | undefined {
    const at = (i: number, step: 1 | -1) => (this.takesCaret(String(i)) ? String(i) : this.cellPa(i, step))
    for (let i = bi + 1; i < this.st.blocks.length; i++) {
      const pa = at(i, 1)
      if (pa) return { pa, o: 0 }
    }
    for (let i = bi - 1; i >= 0; i--) {
      const pa = at(i, -1)
      if (pa) return { pa, o: plen(this.para(pa)!.runs as RRun[]) }
    }
    return undefined
  }

  /**
   * The blocks [lo, hi] a selection of the whole document takes, where there are tables among them (those that begin and
   * end it too); undefined for any other selection. (`s` before `e`)
   */
  private wholeRange(s: Pos, e: Pos): [lo: number, hi: number] | undefined {
    const [a] = path(s.pa)
    const [b] = path(e.pa)
    // (in one table it is a selection of its cells, unless Select all made it)
    if (s.o || (a === b && !this.input.selectingAll)) return undefined
    const all = this.all()
    if (!all || s.pa !== all.a.pa || e.pa !== all.f.pa || e.o !== all.f.o) return undefined
    let lo = a
    let hi = b
    let tables = false
    this.st.blocks.forEach((x, i) => {
      if (x.t !== 'tbl') return
      tables = true
      lo = Math.min(lo, i)
      hi = Math.max(hi, i)
    })
    return tables ? [lo, hi] : undefined
  }

  /**
   * Deletes all of the document, tables too: what is left is a paragraph that looks as its first one did, and after
   * each section break one more, as the file needs.
   */
  private deleteWhole(lo: number, hi: number): Pos {
    // suggesting: the text of every paragraph is marked deleted, and nothing leaves (rows are not tracked)
    if (this.tracking) {
      const pas = this.parasIn(lo, hi)
      const at = { pa: this.endPa(1) ?? pas[0], o: 0 }
      // (a paragraph at a time: an edit of one, emptied, is a deletion of its text and nothing else)
      this.together(() => pas.forEach((pa) => this.replace([pa], [this.withRuns(this.para(pa)!, [])], { a: { pa, o: 0 }, f: { pa, o: 0 } })))
      this.shown({ a: at, f: at })
      return at
    }
    const tops: number[] = []
    for (let i = lo; i <= hi; i++) if (this.para(String(i))) tops.push(i)
    const [i, j] = [tops[0], tops[tops.length - 1]]
    let kept: Paragraph
    let tpl: Paragraph
    if (i === undefined) {
      tpl = this.para(this.endPa(1)!)!
      kept = this.emptyPara(tpl)
    } else {
      tpl = this.st.blocks[i] as Paragraph
      const last = this.st.blocks[j] as Paragraph
      if (tpl.pid === last.pid) kept = this.emptied(i, tpl)
      else {
        const paras = this.st.blocks.slice(i, j + 1).filter((x): x is Paragraph => x.t === 'p' && x.pid !== undefined)
        this.movesText(paras, [[tpl.pid!, '']], 0)
        kept = this.join(tpl, last, [])
      }
    }
    const next: Block[] = [kept]
    for (let k = lo; k <= hi + 1; k++) {
      const x = this.st.blocks[k]
      if (x?.t !== 'sect') continue
      if (next.length > 1) next.push(this.emptied(k - 1, tpl))
      if (k <= hi) next.push(x)
    }
    const at = { pa: String(lo), o: 0 }
    const sel = { a: at, f: at }
    if (i !== undefined) this.replaceBlocks(lo, hi - lo + 1, next, sel)
    else {
      // tables alone (a file a program wrote): the paragraph first, while there is a table to put it next to
      this.together(() => {
        this.replaceBlocks(hi + 1, 0, [kept], sel)
        this.replaceBlocks(lo, hi - lo + 2, next, sel)
      })
      this.emitState(sel)
    }
    return at
  }

  /** the addresses of every paragraph that takes text in blocks [lo, hi], in cells too */
  private parasIn(lo: number, hi: number): string[] {
    const out: string[] = []
    const add = (pa: string) => this.para(pa) && out.push(pa)
    for (let bi = lo; bi <= hi; bi++) {
      const b = this.st.blocks[bi]
      if (b?.t === 'tbl') b.rows.forEach((r, ri) => r.cells.forEach((c, ci) => c.blocks.forEach((_, pi) => add(`${bi}.${ri}.${ci}.${pi}`))))
      else add(String(bi))
    }
    return out
  }

  /**
   * Runs `fn`, a change of paragraphs in many places: each table is written once, at the end, and the state is told
   * once, by the caller.
   */
  private batched(fn: () => void) {
    if (this.batch) return fn()
    const batch: NonNullable<DocxEditor['batch']> = (this.batch = { tables: new Map(), answers: [], seq: 0, noRefocus: false })
    try {
      fn()
    } finally {
      const { tables, answers } = batch
      // (the tables still in the batch: their answers are of it too)
      if (tables.size) this.st.blocks.forEach((b, bi) => b.t === 'tbl' && tables.has(b.tid!) && this.commitTable(bi, [...tables.get(b.tid!)!], true))
      this.batch = undefined
      // (each without what was written again since it was sent, also by a later write of the batch)
      if (answers.length) this.answered(Promise.all(answers).then((all) => together(all.map((x) => this.overtaken(x.res, x.seq)))), batch.seq, batch.noRefocus, undefined, answers.length)
    }
  }

  /** `batched`, and what `fn` did is one step to undo */
  together(fn: () => void) {
    const from = this.history.length
    this.batched(fn)
    const parts = this.history.splice(from)
    if (parts.length) this.history.push(parts.length > 1 ? { ...parts[parts.length - 1], group: parts, selBefore: parts[0].selBefore } : parts[0])
    if (this.history.length > 500) this.history.shift()
  }

  /**
   * See `batched`: the tables to write, by id, with the paragraphs of each to convert; and the answers to what was
   * written meanwhile, taken in as one (each on its own would go through the whole document again)
   */
  private batch?: { tables: Map<number, Set<number>>; answers: Promise<{ res: EditResult; seq: number }>[]; seq: number; noRefocus: boolean }

  selectAll() {
    this.input.selectAll()
  }

  allSelected() {
    return this.input.selectingAll
  }

  /**
   * Suggesting, over tables or section breaks: the text of the paragraphs `pas` from `s` to `e` is struck out, those side
   * by side as in any deletion. What cannot be suggested stays: a table, a section break, the paragraphs around them apart.
   */
  private strike(pas: string[], s: Pos, e: Pos): Pos {
    const groups: string[][] = []
    for (const pa of pas) {
      const g = groups[groups.length - 1]
      if (g && shiftPa(g[g.length - 1], 1) === pa) g.push(pa)
      else groups.push([pa])
    }
    // (the last first: text suggested before is taken out, a paragraph of it whole)
    this.together(() => {
      for (const g of groups.reverse()) {
        const last = g[g.length - 1]
        const [a, f] = [g[0] === s.pa ? s : { pa: g[0], o: 0 }, last === e.pa ? e : { pa: last, o: plen(this.para(last)!.runs as RRun[]) }]
        if (a.pa !== f.pa || a.o !== f.o) opDelete(this, { a, f })
      }
    })
    this.shown({ a: s, f: s })
    return s
  }

  /**
   * Deletes a top-level range that spans tables or section breaks: the end paragraphs are joined, everything between
   * goes. The section breaks stay, each after a paragraph, as in the file, where a paragraph holds one: the joined one
   * has the first, the others keep the paragraph they had, without its text.
   */
  deleteAcross(s: Pos, e: Pos): Pos | null {
    const whole = this.wholeRange(s, e)
    if (whole) return this.deleteWhole(...whole)
    const a = path(s.pa)
    const b = path(e.pa)
    if (a.length !== 1 || b.length !== 1 || a[0] >= b[0]) return null
    if (this.tracking && this.para(s.pa) && this.para(e.pa)) return this.strike(this.parasIn(a[0], b[0]), s, e)
    const first = this.para(s.pa)
    const last = this.para(e.pa)
    if (!first || !last) return null
    // the other parts of the two, where a page break cuts them: the file has a paragraph whole, so they are in the change
    const firsts = this.partsOf(this.st.blocks, first.pid!, a[0])
    const lasts = this.partsOf(this.st.blocks, last.pid!, b[0])
    const head = firsts.slice(0, firsts.indexOf(first))
    const tail = lasts.slice(lasts.indexOf(last) + 1)
    const [lo, hi] = [a[0] - head.length, b[0] + tail.length]
    // refused with a section break or text that is only shown between them: nothing is changed
    if ((head.length || tail.length) && this.st.blocks.slice(a[0] + 1, b[0]).some((x, i) => x.t === 'sect' || (x.t === 'p' && !this.para(String(a[0] + 1 + i))))) return null
    const between = this.st.blocks.slice(a[0] + 1, b[0]).filter((x): x is Paragraph => x.t === 'p' && x.pid !== undefined)
    // (the marks of a field the range holds only a part of stay, as in any deletion: see `staying`)
    const all = [first, ...between, last].flatMap((p) => p.runs as RRun[])
    const stays = staying(all, s.o, plen(all) - plen(last.runs as RRun[]) + e.o)
    const runs = normalize([...splitRuns(first.runs as RRun[], s.o)[0], ...stays, ...splitRuns(last.runs as RRun[], e.o)[1]])
    const joined = this.join(first, last, runs)
    if (head.length || tail.length) {
      const whole: Paragraph[] = [
        // (what a paragraph is made of is said by its first part)
        ...head.map((p, i) => (i ? p : { ...p, orig: joined.orig, edited: true })),
        joined,
        ...tail.map((p) => ({ ...p, pid: joined.pid, from: joined.from ?? joined.pid, edited: true })),
      ]
      // what is between them goes, and then the text, as in any deletion over paragraphs: in a room that one finds its
      // place beside what someone writes meanwhile in the parts that stay, a change of blocks does not
      this.together(() => {
        let end = hi
        for (let i = b[0] - 1; i > a[0]; i--) if (this.st.blocks[i].t !== 'p') this.replaceBlocks(i, 1, [], { a: s, f: s }), end--
        this.replace(Array.from({ length: end - lo + 1 }, (_, i) => String(lo + i)), whole, { a: s, f: s })
      })
      return s
    }
    this.movesText([first, ...between, last], [[first.pid!, linesOf([first]).slice(0, s.o) + linesOf([last]).slice(e.o)]], s.o)
    const next: Block[] = [joined]
    for (let i = a[0] + 1; i <= b[0] + 1; i++) {
      const x = this.st.blocks[i]
      if (x?.t !== 'sect') continue
      // (`last` is the joined paragraph's, its bookmarks too)
      if (next.length > 1) next.push(i > b[0] ? { ...this.emptied(i - 1, first), orig: [] } : this.emptied(i - 1, first))
      if (i < b[0]) next.push(x)
    }
    this.replaceBlocks(a[0], b[0] - a[0] + 1, next, { a: s, f: s })
    return s
  }

  /** the paragraph whose last part is block `bi`, without its content (one made from `tpl` when there is none) */
  private emptied(bi: number, tpl: Paragraph): Paragraph {
    const b = this.st.blocks[bi]
    if (b?.t !== 'p' || b.pid === undefined) return this.emptyPara(tpl)
    const p = this.partsOf(this.st.blocks, b.pid, bi)[0]
    return marked({ ...p, runs: [], edited: true, ro: undefined, caret: this.lookIn(p, 0) })
  }

  // ---------------------------------------------------------------- paragraph factories

  withRuns(p: Paragraph, runs: RRun[]): Paragraph {
    // (one hidden whole that is edited is there: what was typed, or where the caret is)
    const { gone: _, ...shown } = p
    return { ...shown, runs: runs as Inline[], edited: true, ...(runs.length ? {} : { caret: this.lookIn(p, 0) }) }
  }

  /** the look text goes on in from offset `o` of `p`, in a paragraph with nothing in it: that of a text run and no more (no link, comment or tracked change) */
  private lookIn(p: Paragraph, o: number): Inline | undefined {
    // (not of a content control's prompt: what is typed in the empty paragraph would look like one)
    const near = runAt((p.runs as RRun[]).filter((x) => !x.ph), o) ?? (p.caret || p.pd?.mark ? (this.defaultRun(p) as RRun) : undefined)
    if (!near) return undefined
    const { s, src, d } = outOfLink(near, (p.runs as RRun[]).find((x) => x.t === 'text' && linkOf(x) === undefined)) as Inline & { t: 'text' }
    return { t: 'text', text: '', s, ...(src ? { src } : {}), ...(d ? { d } : {}) }
  }

  private origOf(p: Paragraph): number[] {
    return p.orig ?? (p.pid === (p.from ?? p.pid) ? [p.pid!] : [])
  }

  defaultRun(p: Paragraph): Partial<RRun> | undefined {
    const last = p.caret ? undefined : ([...p.runs].reverse().find((r) => r.t === 'text') as RRun | undefined)
    if (last) return { ...last, text: '' }
    // (what is typed is written with what the mark was: the look read from the file says only how that shows)
    const { src, set } = p.pd?.mark ?? {}
    return { t: 'text', s: { sz: p.markSz, font: p.markFont }, ...(src ? { src } : {}), ...(set ? { d: set } : {}), ...p.caret, text: '' } as Partial<RRun>
  }

  linkPast(pa: string, dir: 1 | -1): string | undefined {
    const pid = this.para(pa)?.pid
    // (through parts with nothing in them)
    for (let at = shiftPa(pa, dir), p = this.para(at); p && p.pid === pid; at = shiftPa(at, dir), p = this.para(at)) {
      const runs = (p.runs as RRun[]).filter((x) => rlen(x))
      if (runs.length) return linkOf(runs.at(dir < 0 ? -1 : 0))
    }
    return undefined
  }

  split(p: Paragraph, left: RRun[], right: RRun[], atEnd: boolean): [Paragraph, Paragraph] {
    // (the paragraph mark, and a change of it, stays with the second half)
    const a: Paragraph = { ...this.withRuns(p, left), end: undefined }
    const b: Paragraph = {
      ...p,
      runs: right as Inline[],
      pid: this.nextPid++,
      from: p.from ?? p.pid,
      orig: [],
      edited: true,
      pb: false,
      br: undefined,
      holds: undefined,
      ver: 0,
      caret: right.length ? undefined : this.lookIn(p, plen(left)),
    }
    // (a format picked with nothing typed in it yet goes along)
    if (!right.length && this.pend) b.caret = { t: 'text', text: '', ...b.caret, s: { ...(b.caret as { s?: RunStyle })?.s, ...this.pend.s }, d: { ...(b.caret as { d?: RunSet })?.d, ...this.pend.d } } as Inline
    // The page break before the paragraph stays with its first half, at the start of a paragraph too: what is on its page
    // stays there. The second half is written from the same paragraph of the file, or has the style that sets the break.
    // (Said of every one: whether there is a break to keep away is the engine's to know. A style picked a moment ago
    // has not been answered yet, and of a paragraph a page break in its text cuts, the first part has the property.)
    b.pd = { ...b.pd, pageBreak: false }
    if (atEnd) {
      const next = this.styles.find((s) => s.id === p.sid)?.next
      if (next && next !== p.sid) {
        // (as the style says: what was set on the text of the heading is the heading's)
        b.pd = { ...restyled(b, next), mark: { bare: true } }
        b.sid = next
        b.caret = b.markSz = b.markFont = undefined
      }
    }
    return [a, b]
  }

  join(a: Paragraph, b: Paragraph, runs: RRun[]): Paragraph {
    const p: Paragraph = { ...this.withRuns(a, runs), orig: [...this.origOf(a), ...this.origOf(b)], end: b.end, ...(b.holds ? { holds: true } : {}) }
    // (an Enter at the start taken back: the mark is again the one of the text, which the half without any had its own for)
    const back = !a.runs.length && b.runs.length && a.pd?.mark && a.sid === b.sid && (a.from ?? a.pid) === (b.from ?? b.pid)
    return back ? { ...p, pd: markedAs(p.pd, b.pd?.mark), markSz: b.markSz, markFont: b.markFont } : p
  }

  // ---------------------------------------------------------------- mutation core

  /**
   * `next` replaces `was` on the page: measured again soon, laid out meanwhile as `was` was (its height; its rows when
   * a table keeps the same rows; its lines when it is the same paragraph edited, `same`)
   */
  private estimate(was: Block | undefined, next: Block, same = false) {
    this.st.heights.set(next, (was && this.st.heights.get(was)) ?? 0)
    const l = was && this.st.lines?.get(was)
    if (l && next.t === 'tbl' && was.t === 'tbl' && next.rows.length === was.rows.length) this.st.lines!.set(next, l)
    else if (l && same && next.t === 'p' && was.t === 'p') this.st.lines!.set(next, shifted(l, runsText(was.runs as RRun[]), runsText(next.runs as RRun[])))
    this.st.dirty.add(next)
  }

  /** the tables made anew by the answer being applied: nothing else has them yet, so more of it is put into them as they are (a long table is copied once, not for each of its cells) */
  private fresh?: Set<Table>

  private splice(pa: string, count: number, next: Block[]): Block[] {
    const c = this.container(pa)!
    if (!c.cell) {
      this.st.blocks.splice(c.at, count, ...next)
      return this.st.blocks
    }
    const [bi, ri, ci] = c.cell
    const t = this.st.blocks[bi] as Table
    const blocks = [...c.list]
    blocks.splice(c.at, count, ...next)
    const addr = path(pa)
    if (addr.length > 4) {
      const nt = this.withCellBlocks(t, addr, 0, blocks)
      this.estimate(t, nt)
      this.st.blocks[bi] = nt
      return blocks
    }
    const row = { ...t.rows[ri], cells: t.rows[ri].cells.map((cell, j) => (j !== ci ? cell : { ...cell, blocks })) }
    if (this.fresh?.has(t)) {
      t.rows[ri] = row
      return blocks
    }
    const rows = t.rows.slice()
    rows[ri] = row
    const nt: Table = { ...t, rows }
    this.fresh?.add(nt)
    this.estimate(t, nt)
    this.st.blocks[bi] = nt
    return blocks
  }

  /**
   * The page-break parts right after an edited range that belonged to the paragraph the range ended with: they follow
   * the paragraph that ends it now (the second half of a split, Enter's new paragraph, a paste's last line), as they
   * were and as they are (the edit changed them too: its commit carries them). `list`: the blocks the range is in;
   * `from`: where the range ends now.
   */
  private followParts(list: Block[], from: number, lastB: Block | undefined, lastN: Block | undefined): [Paragraph, Paragraph][] {
    const moved: [Paragraph, Paragraph][] = []
    if (lastB?.t !== 'p' || lastN?.t !== 'p' || lastB.pid === undefined || lastN.pid === undefined || lastB.pid === lastN.pid) return moved
    for (let k = from; k < list.length; k++) {
      const b = list[k]
      if (b.t !== 'p' || b.pid !== lastB.pid || !b.pb) break
      list[k] = { ...b, pid: lastN.pid, from: lastN.from ?? lastN.pid, edited: true }
      // (nobody edited it: undo and redo of the steps around this one still know it, see `sameNow`)
      this.converted(b, list[k] as Paragraph)
      moved.push([b, list[k] as Paragraph])
    }
    return moved
  }

  replace(pas: string[], next: Paragraph[], sel: Sel, opts: ReplaceOpts & { history?: boolean } = {}): Sel | void {
    const before = pas.map((pa) => this.para(pa)!)
    if (before.some((b) => !b)) return
    // (paragraphs that are not neighbours, a command on the whole document: a run of neighbours at a time)
    if (pas.some((pa, i) => i && pa !== shiftPa(pas[0], i))) {
      const runs: number[] = [0]
      for (let i = 1; i < pas.length; i++) if (pas[i] !== shiftPa(pas[i - 1], 1)) runs.push(i)
      this.together(() =>
        runs.forEach((from, k) => {
          const to = runs[k + 1] ?? pas.length
          const some = { a: { pa: pas[from], o: 0 }, f: { pa: pas[to - 1], o: plen(next[to - 1].runs as RRun[]) } }
          this.replace(pas.slice(from, to), next.slice(from, to), some, opts)
        }),
      )
      const last = this.history[this.history.length - 1]
      if (last?.group) (last.selBefore = sel), (last.selAfter = sel)
      this.pendingSel = sel
      this.emitState(sel)
      return sel
    }
    // where in the paragraph what the edit replaces ends: where the caret was, for a letter typed
    const end = opts.keep && plen(before[before.length - 1].runs as RRun[]) - opts.keep[1] + (opts.after ?? 0)
    // suggesting: what the edit takes out stays (deleted), what it puts in is marked inserted
    if (this.tracking && opts.history !== false && !UNTRACKED.has(opts.label ?? '')) {
      const r = trackEdit(before, next, pas[0], sel, this.input.caret, this.mark(), opts.keep, !this.client.info?.imported, this.cutting)
      next = r.next
      sel = r.sel
      // (what the edit takes out is still there)
      opts = { ...opts, keep: undefined }
      if (next.length === 1 && before.length === 1 && opts.label === 'type') opts = { ...opts, remount: true }
    }
    if (opts.remount) next = next.map((p) => ({ ...p, ver: (p.ver ?? 0) + 1 }))
    const c = this.container(pas[0])!
    const at = c.at
    if (opts.history !== false) next = next.map((p, i) => (p.caret && !p.runs.length && emptiedBy(before, p) && !(i === 0 && samePara(c.list[at - 1], p)) && !(i === next.length - 1 && samePara(c.list[at + pas.length], before[before.length - 1])) ? marked(p) : p))
    // an empty item typed in with a format just picked: its number or bullet has the look of the mark, which gets it too
    const [p] = next
    if (opts.label === 'type' && opts.history !== false && !this.tracking && pas.length === 1 && next.length === 1 && !p.pb && !before[0].runs.length && p.runs.length && listOf(p))
      next = [{ ...p, pd: marked({ ...p, caret: this.lookIn(p, 0) }).pd }]
    const ends = c.cell ? undefined : this.endsAt(at - 1, at)
    const list = this.splice(pas[0], pas.length, next)
    // split paragraphs: trailing page-break parts follow the paragraph that now ends the range
    const moved = this.followParts(list, at + next.length, before[before.length - 1], next[next.length - 1])
    // heights: estimate from what was there, remeasure soon
    if (!c.cell) {
      next.forEach((p, i) => this.estimate(before[i] ?? before[0], p, before.length === next.length))
      for (const k of [at - 1, at + next.length]) if (list[k]) this.st.dirty.add(list[k])
      if (at < this.st.frontier) this.st.frontier = Math.max(0, this.st.frontier + next.length - pas.length)
    }
    if (opts.history !== false) {
      const now = Date.now()
      const last = this.history[this.history.length - 1]
      const label = opts.apart ? 'replace' : (opts.label ?? 'edit')
      const selBefore = this.input.caret ?? sel
      // same paragraph, not just same address: a collaborator's edit above can bring another paragraph to that address
      // (and where the last letter left the caret: moved to another place, it starts another step, as in Word)
      const typing = label === 'type' && last?.label === 'type' && pas.length === 1 && next.length === 1 && last.after.length === 1 && (end === undefined || end === last.selAfter.f.o)
      // (not one step with typing a collaborator's edit of the paragraph came after: undoing it would take theirs along)
      if (typing && last.pas[0] === pas[0] && last.after[0].pid === before[0].pid && now - last.t < 1500 && !this.editedSince(last, last.after)) {
        last.after = next
        last.selAfter = sel
        last.t = now
        last.at = ++this.tick
        last.keep = last.keep && opts.keep && [Math.min(last.keep[0], opts.keep[0]), Math.min(last.keep[1], opts.keep[1])]
      } else {
        let part = 0
        if (before[0].pb) for (let i = at - 1; i >= 0 && sameBlock(list[i], before[0]); i--) part++
        this.history.push({ pas, before, after: next, selBefore, selAfter: sel, label, t: now, at: ++this.tick, made: this.tick, keep: opts.keep, ...(part ? { part } : {}) })
        if (this.history.length > 500 && !this.batch) this.history.shift()
      }
      this.future = []
      this.forget()
    }
    if (ends) this.writeEnds(ends, at - 1, at)
    this.commit(pas[0], before, next, opts.want)
    // (with the parts that went to another paragraph, as they were and are: what puts the edit back, a collaboration
    // rebase, puts them back as they were, not with the id they took)
    const over = overAlike(before, next, opts.keep)
    const keep = opts.keep && opts.keep[0] >= 0 ? ([opts.keep[0], moved.reduce((n, [p]) => n + plen(p.runs as RRun[]) + 1, opts.keep[1])] as [number, number]) : undefined
    this.onCommit?.({ kind: 'paras', before: [...before, ...moved.map((m) => m[0])], next: [...next, ...moved.map((m) => m[1])], over, keep })
    // a collaborator's paragraphs may come with the look a style had before it changed
    if (opts.label === 'collab') this.catchUp()
    this.pendingSel = sel
    this.pendingNoRefocus = this.input.formatting
    this.onDirty?.()
    this.changed()
    // the caret may not move (formatting): refresh the toolbar from the new runs
    this.emitState(sel)
    return sel
  }

  /**
   * Puts `p`, a paragraph `replace` removed on its own, back at address `pa`, where no paragraph next to it can place
   * it (tables on both sides, an emptied cell). Only to revert that removal (a collaboration rebase): no history
   * entry, no commit event. The engine puts it back where it stood.
   */
  restore(pa: string, p: Paragraph) {
    const c = this.container(pa)
    if (!c || p.pid === undefined || c.at > c.list.length) return
    const ends = c.cell ? undefined : this.endsAt(c.at - 1, c.at)
    const list = this.splice(pa, 0, [p])
    if (ends) {
      this.writeEnds(ends, c.at - 1, c.at)
      if (!this.st.heights.has(p)) this.st.heights.set(p, 0)
      this.st.dirty.add(p)
      for (const k of [c.at - 1, c.at + 1]) if (list[k]) this.st.dirty.add(list[k])
      if (c.at < this.st.frontier) this.st.frontier++
    }
    if (c.cell && (this.st.blocks[c.cell[0]] as Table).tid !== undefined) this.commitTable(c.cell[0])
    else this.sendParas(p.pid, [this.specOf(list, this.partsOf(list, p.pid, c.at), c.at)])
    this.onDirty?.()
    this.changed()
  }

  /** contiguous blocks sharing `pid` around index `near` */
  private partsOf(list: Block[], pid: number, near: number): Paragraph[] {
    let i = near
    while (i > 0 && (list[i - 1] as Paragraph).pid === pid && list[i - 1].t === 'p') i--
    const out: Paragraph[] = []
    for (; i < list.length && list[i].t === 'p' && (list[i] as Paragraph).pid === pid; i++) out.push(list[i] as Paragraph)
    return out
  }

  /**
   * What the paragraph with these parts, in `list`, is written as: it ends with the section break after it there. (Of a
   * paragraph a page break cuts, the last part says.) `near`: where that part is, or a place before it
   */
  private specOf(list: Block[], parts: Paragraph[], near = 0): ParaSpec {
    return { ...paraSpec(parts), keepSect: sectAfter(list, list.indexOf(parts[parts.length - 1], near)) }
  }

  /** the paragraphs that end in blocks [from, to), or before a table there: where, and what each is written to end with (see `sectAfter`) */
  private endsAt(from: number, to: number): Map<number, { at: number; sect: number | boolean }> {
    const { blocks } = this.st
    const out = new Map<number, { at: number; sect: number | boolean }>()
    while (from > 0 && blocks[from]?.t === 'tbl') from--
    for (let i = Math.max(0, from); i < Math.min(to, blocks.length); i++) {
      const b = blocks[i]
      const after = blocks[i + 1]
      if (b.t === 'p' && b.pid !== undefined && !b.ro && !(after?.t === 'p' && after.pid === b.pid)) out.set(b.pid, { at: i, sect: sectAfter(blocks, i) })
    }
    return out
  }

  /**
   * Writes the paragraphs that end in blocks [from, to) and end a section now where they did not (`had`, as `endsAt`
   * gave them), or the other way round: what follows them changed, not they. Each in its place. (Never one that is read
   * only: the model does not hold all of it.)
   */
  private writeEnds(had: ReturnType<DocxEditor['endsAt']>, from: number, to: number) {
    for (const [pid, { at, sect }] of this.endsAt(from, to))
      if (had.has(pid) && had.get(pid)!.sect !== sect) this.sendParas(pid, [this.specOf(this.st.blocks, this.partsOf(this.st.blocks, pid, at), at)])
  }

  private commit(pa: string, before: Paragraph[], next: Paragraph[], want?: boolean) {
    const c = this.container(pa)!
    // (a paragraph new here is converted too: its look, its style, its list marker were taken from the paragraph it came
    // from, and the worker says what it is; a collaborator's copy, which converts what it receives, shows that. So is one
    // that takes in the text of a paragraph gone (a join): that text came with the look of its own paragraph's style;
    // and one with no text given some: the text had no text run to take its look from, only the paragraph mark's or a
    // picture's)
    const was = (p: Paragraph) => before.find((b) => b.pid === p.pid)
    const texted = (p: Paragraph) => p.runs.some((r) => r.t === 'text' && r.text.length > 0)
    const structural =
      want ||
      next.some((p) => p.pd !== was(p)?.pd || !was(p) || (!texted(was(p)!) && texted(p))) ||
      before.some((b) => !next.some((p) => p.pid === b.pid))
    if (c.cell && (this.st.blocks[c.cell[0]] as Table).tid !== undefined) {
      this.commitTable(c.cell[0], structural ? [...before, ...next].map((p) => p.pid!) : [])
      return
    }
    const list = c.list
    const pids: number[] = []
    next.forEach((p) => p.pid !== undefined && !pids.includes(p.pid) && pids.push(p.pid))
    const specs = pids.map((pid) => {
      const idx = c.at + next.findIndex((p) => p.pid === pid)
      return this.specOf(list, this.partsOf(list, pid, idx), idx)
    })
    const remove: number[] = []
    for (const b of before) {
      if (b.pid === undefined || pids.includes(b.pid) || remove.includes(b.pid)) continue
      const still = list.findIndex((x) => x.t === 'p' && (x as Paragraph).pid === b.pid)
      if (still >= 0) specs.push(this.specOf(list, this.partsOf(list, b.pid, still), still))
      else remove.push(b.pid)
    }
    const anchor = before[0].pid!
    // (a comment range whose text left these paragraphs is marked anew where its text is when the document is saved)
    this.sendParas(anchor, specs, remove, structural)
  }

  /** writes paragraphs (`remove`: taken out); `want`: their style or list changed, their conversion is needed */
  private sendParas(anchor: number, list: ParaSpec[], remove: number[] = [], want = false, beside?: BlockPlace) {
    // also while an earlier conversion is still due: its answer comes back after this write and can't be applied (see applyResult)
    const convert = want || list.some((x) => this.stale.has(x.pid))
    const pids = list.map((x) => x.pid)
    this.send('docx.edit', { anchor, list, remove, want: convert, ...(beside ? { beside } : {}) }, [...pids, ...remove], convert ? pids : [])
  }

  /**
   * Sends a write to the worker: `pids` the paragraphs it carries, `convert` those whose conversion it asks for (they
   * are `stale` until one is applied). The answer is applied to the paragraphs no later write carried (applyResult).
   */
  private send(method: 'docx.edit' | 'docx.table', op: EditOp | TableOp, pids: number[], convert: number[]) {
    const seq = ++this.writes
    for (const pid of pids) this.writtenIn.set(pid, seq)
    for (const pid of convert) (this.stale.add(pid), this.askedIn.set(pid, seq))
    this.inflight++
    // Asynchronous conversion must preserve the host control's focus after a format command.
    const noRefocus = this.input.formatting
    const answer = (this.client.call as (m: string, op: EditOp | TableOp) => Promise<EditResult>)(method, op)
    // (the look of a table new to the file is taken in by its own id: see `applyResult`)
    if (!this.batch || (op as TableOp).tid !== undefined) return this.answered(answer, seq, noRefocus, (op as TableOp).tid, 1)
    this.batch.answers.push(answer.then((res) => ({ res, seq })))
    this.batch.seq = seq
    this.batch.noRefocus ||= noRefocus
  }

  /** takes in the answer to `writes` writes, the last of them number `seq` */
  private answered(answer: Promise<EditResult>, seq: number, noRefocus: boolean, tid: number | undefined, writes: number) {
    void answer
      .finally(() => (this.inflight -= writes))
      .then((res) => {
        // Conversion can change the look after replace's optimistic notification. Use the selection now,
        // after completing the edit, so the toolbar also sees the current history and busy state. The last answer
        // in is told even when it changed nothing (an obsolete one): what is published then is the model as it
        // stands, no longer busy, never the look of an obsolete answer.
        if (this.applyResult(res, seq, noRefocus, tid) || this.settled) this.emitState(this.input.sel())
      })
      // (a listener that throws included: reported here, not left as an unhandled rejection)
      .catch((e) => console.error('[office-engine] edit failed', e))
  }

  /**
   * The answer to write `seq` without the conversions of paragraphs written again since. Those are asked for once more
   * where no later write did: the worker converts more than was asked (a cell that moved looks another way), says so
   * once, and a write sent before the editor heard of it would not bring it again.
   */
  private overtaken(res: EditResult, seq: number): EditResult {
    const late = Object.keys(res.blocks).map(Number).filter((pid) => (this.writtenIn.get(pid) ?? 0) > seq)
    if (!late.length) return res
    // (with their markers: those are as old as the conversion, see `applyResult`)
    const blocks = { ...res.blocks }
    const markers = { ...res.markers }
    for (const pid of late) (delete blocks[pid], delete markers[pid])
    this.askAgain(late.filter((pid) => (this.askedIn.get(pid) ?? 0) <= seq))
    return { ...res, blocks, markers }
  }

  /** has the worker convert these paragraphs, as they stand now */
  private askAgain(pids: number[]) {
    if (!pids.length) return
    const places = this.places()
    const tables = new Map<number, number[]>()
    for (const pid of pids) {
      // (gone since: nothing to show)
      const at = places.get(pid)?.[0]
      if (!at) continue
      this.stale.add(pid)
      const bi = path(at.pa)[0]
      const t = this.st.blocks[bi]
      if (t.t === 'tbl' && t.tid !== undefined) (tables.get(bi) ?? tables.set(bi, []).get(bi)!).push(pid)
      else this.sendParas(pid, [this.specOf(at.list, this.partsOf(at.list, pid, at.index), at.index)], [], true)
    }
    for (const [bi, want] of tables) this.commitTable(bi, want)
  }

  get busy() {
    return this.inflight > 0
  }

  /**
   * Every write answered and taken in. An answer held for an IME composition is not: the state is published when the
   * composition ends and the answer is applied (composed), not before, with the look it is about to replace.
   */
  private get settled() {
    return !this.inflight && !this.held.length
  }

  // ---------------------------------------------------------------- comments

  private paraPos(p: Pos): ParaPos | null {
    const para = this.para(p.pa)
    if (!para || para.pid === undefined) return null
    const k = this.locate(para.pid).findIndex((l) => l.pa === p.pa)
    return k < 0 ? null : { pid: para.pid, k, o: p.o }
  }

  /** the block address and offset of `d` now; null when its paragraph is gone */
  posOf(d: ParaPos): Pos | null {
    const locs = this.locate(d.pid)
    const l = locs[Math.min(d.k, locs.length - 1)]
    const p = l && this.para(l.pa)
    return p ? { pa: l.pa, o: Math.min(d.o, plen(p.runs as RRun[])) } : null
  }

  /** what a new comment covers: the selection, or the word at the caret; null when there is no text there */
  commentRange(sel: Sel | null = this.input.sel() ?? this.input.lastSel): CommentRange | null {
    if (!sel) return null
    const r = this.selectedParas(sel)
    if (!r) return null
    let { s, e } = r
    if (collapsed(sel)) {
      const t = runsText(this.para(s.pa)!.runs as RRun[])
      let a = s.o
      let b = s.o
      while (a > 0 && WORD.test(t[a - 1])) a--
      while (b < t.length && WORD.test(t[b])) b++
      if (a === b) return null
      s = { pa: s.pa, o: a }
      e = { pa: s.pa, o: b }
    }
    let quote = ''
    r.pas.forEach((pa, i) => {
      const t = runsText(this.para(pa)!.runs as RRun[])
      quote += (i ? ' ' : '') + t.slice(pa === s.pa ? s.o : 0, pa === e.pa ? e.o : t.length)
    })
    quote = quote.replace(/\uFFFC/g, '').replace(/\s+/g, ' ').trim()
    const a = this.paraPos(s)
    const f = this.paraPos(e)
    if (!a || !f || !quote) return null
    return { a, f, quote: quote.length > QUOTE_MAX ? quote.slice(0, QUOTE_MAX - 1) + '…' : quote }
  }

  /** the paragraphs `range` is in, as they read now; null when it is in none */
  commentParas(range: CommentRange): CommentParas | null {
    const s = this.posOf(range.a)
    const f = this.posOf(range.f)
    const r = s && f && this.selectedParas({ a: s, f })
    if (!r) return null
    const places = this.places()
    const out: CommentParas = []
    for (const pa of r.pas) {
      const { pid, runs } = this.para(pa)!
      const k = pid === undefined ? -1 : places.get(pid)!.findIndex((l) => l.pa === pa)
      if (pid === undefined || k < 0) return null
      out.push({ pid, k, text: runsText(runs as RRun[]) })
    }
    return out
  }

  /** which of these paragraphs are `untouched` (one pass over the document for all of them) */
  parasUntouched(all: CommentParas[]): boolean[] {
    const places = this.places()
    const now = (pid: number, k: number) => {
      const l = places.get(pid)?.[k]
      return l && { pa: l.pa, text: runsText((l.list[l.index] as Paragraph).runs as RRun[]) }
    }
    // (into, out of or across a table the next paragraph is not the next address: the next in the document)
    let order: Map<string, number> | undefined
    const container = (pa: string) => pa.slice(0, pa.lastIndexOf('.') + 1)
    const follows = (a: string, b: string) => {
      if (container(a) === container(b) && b === shiftPa(a, 1)) return true
      order ??= new Map(this.allParas().map((x, i) => [x.pa, i]))
      return order.get(b) === (order.get(a) ?? NaN) + 1
    }
    return all.map((was) => untouched(was, now, follows))
  }

  /** marks `range` as covered by comment thread `id` (one undo step); false when its text is gone */
  markComment(id: string, range: CommentRange): boolean {
    const s = this.posOf(range.a)
    const e = this.posOf(range.f)
    if (!s || !e) return false
    const sel = { a: s, f: e }
    const r = this.selectedParas(sel)
    if (!r) return false
    let any = false
    const next = r.pas.map((pa) => {
      const p = this.para(pa)!
      const a = pa === r.s.pa ? r.s.o : 0
      const b = pa === r.e.pa ? r.e.o : plen(p.runs as RRun[])
      if (b > a) any = true
      return this.withRuns(p, markRange(p.runs as RRun[], a, b, id, true))
    })
    if (!any) return false
    this.replace(r.pas, next, { a: r.e, f: r.e }, { label: 'comment' })
    return true
  }

  /**
   * The first place of each comment thread the document marks: in the body in document order, then in `others`
   * (headers, footers and notes, which the view has)
   */
  commentPlaces(others: Story[] = []): Map<string, CommentPlace> {
    const out = new Map<string, CommentPlace>()
    const quotes = new Map<string, string>()
    const add = (id: string, text: string) => {
      const q = quotes.get(id)
      if (q !== undefined && q.length >= QUOTE_MAX) return
      quotes.set(id, q === undefined ? text : q + text)
    }
    const para = (p: Paragraph, at: Omit<CommentPlace, 'quote'>) => {
      let o = 0
      const seen = new Set<string>()
      for (const id of p.br?.cm ?? []) if (!out.has(id)) out.set(id, { ...at, o: at.where === 'textbox' ? at.o : o, quote: '' })
      for (const r of p.runs) {
        if (r.cm) {
          for (const id of r.cm) {
            if (!out.has(id)) out.set(id, { ...at, o: at.where === 'textbox' ? at.o : o, quote: '' })
            // paragraphs are joined by a space
            if (!seen.has(id) && quotes.has(id)) add(id, ' ')
            seen.add(id)
            if (r.t === 'text') add(id, r.text)
          }
        }
        o += r.t === 'text' ? r.text.length : 1
      }
    }
    eachParagraph(this.st.blocks, (p, s) => para(p, { pa: s.pa ?? s.at, o: s.box ?? 0, ...(s.box === undefined ? {} : { where: 'textbox' as const }) }))
    for (const story of others) eachParagraph(story.blocks, (p) => para(p, { pa: '', o: 0, where: story.kind, story }))
    for (const [id, place] of out) {
      const q = (quotes.get(id) ?? '').replace(/\s+/g, ' ').trim()
      place.quote = q.length > QUOTE_MAX ? q.slice(0, QUOTE_MAX - 1) + '…' : q
    }
    return out
  }

  private locate(pid: number): { list: Block[]; index: number; pa: string }[] {
    const out: { list: Block[]; index: number; pa: string }[] = []
    this.st.blocks.forEach((b, bi) => {
      if (b.t === 'p' && b.pid === pid) out.push({ list: this.st.blocks, index: bi, pa: String(bi) })
      else if (b.t === 'tbl')
        b.rows.forEach((r, ri) =>
          r.cells.forEach((cell, ci) =>
            cell.blocks.forEach((x, pi) => {
              if (x.t === 'p' && x.pid === pid) out.push({ list: cell.blocks, index: pi, pa: `${bi}.${ri}.${ci}.${pi}` })
            }),
          ),
        )
    })
    return out
  }

  /** `locate` for every paragraph at once */
  private places(): Map<number, { list: Block[]; index: number; pa: string }[]> {
    const out = new Map<number, { list: Block[]; index: number; pa: string }[]>()
    const scan = (list: Block[], pa: string) =>
      list.forEach((b, index) => {
        if (b.t !== 'p' || b.pid === undefined) return
        const at = { list, index, pa: pa + index }
        const locs = out.get(b.pid)
        if (locs) locs.push(at)
        else out.set(b.pid, [at])
      })
    scan(this.st.blocks, '')
    this.st.blocks.forEach((b, bi) => b.t === 'tbl' && b.rows.forEach((r, ri) => r.cells.forEach((c, ci) => scan(c.blocks, `${bi}.${ri}.${ci}.`))))
    return out
  }

  private put(pa: string, p: Paragraph) {
    const c = this.container(pa)
    if (!c) return
    const old = c.list[c.at]
    this.splice(pa, 1, [p])
    if (!c.cell) this.estimate(old, p, true)
  }

  /** applies the answer to write `seq`; true when something changed */
  private applyResult(res: EditResult, seq: number, noRefocus: boolean, tid?: number): boolean {
    this.fresh = new Set()
    try {
      return this.takeResult(res, seq, noRefocus, tid)
    } finally {
      this.fresh = undefined
    }
  }

  private takeResult(res: EditResult, seq: number, noRefocus: boolean, tid?: number): boolean {
    // never rebuild paragraphs under an IME composition: the answer waits for its end (composed)
    if (this.input.isComposing) {
      this.held.push({ res, seq, noRefocus, tid })
      return false
    }
    // written again since: the later write's answer is the one applied
    res = this.overtaken(res, seq)
    let touched = false
    // the caret inside a rebuilt paragraph is put back after the render (same offsets: the text is the same)
    const sel = this.input.readSel()
    const rebuilt = new Set<string>()
    // the look of a table new to the file, as it was written
    if (res.look && tid !== undefined) {
      const bi = this.st.blocks.findIndex((b) => b.t === 'tbl' && b.tid === tid && !b.look)
      if (bi >= 0) {
        const was = this.st.blocks[bi] as Table
        const t = dressTable({ ...was, look: res.look })
        this.estimate(was, t)
        this.st.blocks[bi] = t
        touched = true
      }
    }
    // re-converted paragraphs (style / list changes): only if not edited again meanwhile
    const converted = Object.entries(res.blocks)
    // (many: where each is, found in one pass; a command on a long table gets all of it back)
    const found = converted.length > 8 ? this.places() : undefined
    for (const [k, blocks] of converted) {
      const pid = Number(k)
      this.stale.delete(pid)
      const locs = found ? (found.get(pid) ?? []) : this.locate(pid)
      const paras = blocks.filter((b): b is Paragraph => b.t === 'p')
      if (!locs.length || paras.length !== locs.length) continue
      locs.forEach((l, i) => {
        const was = l.list[l.index] as Paragraph
        const p = { ...paras[i], from: was.from, orig: was.orig, pd: was.pd, edited: was.edited, ver: was.ver, pb: was.pb }
        this.put(l.pa, p)
        // (the first part starts a page when the file says so: the property set or taken off, another style; the others
        // follow a page break in the text)
        if (i === 0) p.pb = paras[0].pb
        // converted with the styles as they are by now
        this.lookAt.set(p, this.styleGen)
        this.converted(was, p)
        rebuilt.add(l.pa)
      })
      touched = true
    }
    // list numbering changes anywhere in the document. A paragraph converted above but written again since gets its
    // marker with that later write's conversion (the marker it has then may be this one, so it is not in that answer's).
    const inner = new Map<number, EditResult['markers'][number]>()
    const markers = Object.entries(res.markers)
    const places = markers.length ? this.places() : undefined
    for (const [k, m] of markers) {
      const pid = Number(k)
      const locs = places!.get(pid)
      if (!locs) inner.set(pid, m)
      for (const loc of locs ?? []) {
        const p = loc.list[loc.index] as Paragraph
        if ((loc.list[loc.index - 1] as Paragraph | undefined)?.pid === p.pid) continue
        const q = { ...p, marker: markerIn(m), lst: m?.lst }
        this.put(loc.pa, q)
        this.converted(p, q)
        touched = true
      }
    }
    // (those in a table or a text box inside: no address leads to them)
    if (inner.size)
      for (const [bi, b] of this.st.blocks.entries()) {
        const now = withMarkers(b, inner, (was, p) => this.converted(was, p))
        if (now === b) continue
        this.renumbered.set(now, this.unnumbered(b))
        this.estimate(b, now, true)
        this.st.blocks[bi] = now
        touched = true
      }
    // the numbers of the notes, anywhere in the document too
    if (res.notes)
      for (const [bi, b] of this.st.blocks.entries()) {
        const now = withNotes(b, res.notes, (was, p) => this.converted(was, p))
        if (now === b) continue
        if (b.t !== 'p') this.renumbered.set(now, this.unnumbered(b))
        else rebuilt.add(String(bi))
        this.estimate(b, now, true)
        this.st.blocks[bi] = now
        touched = true
      }
    if (!touched) return false
    if (sel && !this.pendingSel && (rebuilt.has(sel.a.pa) || rebuilt.has(sel.f.pa))) {
      this.pendingSel = sel
      this.pendingNoRefocus = noRefocus
    }
    this.changed()
    return true
  }

  /** an IME composition ended (its text is in): the answers that came meanwhile are applied, the toolbar told */
  composed() {
    let applied = false
    for (const { res, seq, noRefocus, tid } of this.held.splice(0)) applied = this.applyResult(res, seq, noRefocus, tid) || applied
    if (applied || this.settled) this.emitState(this.input.sel())
  }

  // ---------------------------------------------------------------- history

  /**
   * current address of the first block of `list` (paragraphs by pid, tables by identity), `empty` for an empty list; undefined
   * when gone. Of a paragraph a page break cuts, the part the others of `list` follow: the very one, else the `part`th
   */
  private whereNow(list: Block[], empty: string, part = 0, at?: string): string | undefined {
    const b = list[0]
    if (!b) return empty
    // (the parts of a command on the whole document: each still at `at`, where a search for every one of them would go
    // through the document as often as it has paragraphs)
    if (this.batch && at !== undefined && list.length === 1 && b.t === 'p' && b.pid !== undefined) {
      const c = this.container(at)
      const x = c?.list[c.at]
      if (x?.t === 'p' && x.pid === b.pid && sameBlock(b, x) && (c!.list[c!.at - 1] as Paragraph | undefined)?.pid !== b.pid && (c!.list[c!.at + 1] as Paragraph | undefined)?.pid !== b.pid) return at
    }
    if (b.t === 'p') {
      const locs = b.pid !== undefined ? this.locate(b.pid) : []
      const fits = locs.filter((l) => list.every((x, i) => l.list[l.index + i] && sameBlock(x, l.list[l.index + i])))
      return (fits.find((l) => this.sameNow(b, l.list[l.index])) ?? fits.find((l) => l === locs[part]) ?? fits[0] ?? locs[0])?.pa
    }
    if (b.t === 'tbl') {
      const i = this.st.blocks.findIndex((x) => x.t === 'tbl' && ((b.tid !== undefined && x.tid === b.tid) || (b.item !== undefined && x.item === b.item)))
      return i >= 0 ? String(i) : undefined
    }
    return empty
  }

  /**
   * where the blocks of `list` stand now: the block they start at and how many of them follow in a row (`runOf`).
   * A paragraph cut in parts by page breaks has its id on every part: the part the others follow is the one. Nothing:
   * the first of them is gone (a collaborator removed it). `empty`: where an empty list stood.
   */
  private placeOf(list: Block[], empty: number): { bi: number; n: number } | undefined {
    const first = list[0]
    if (!first) return { bi: empty, n: 0 }
    let best: { bi: number; n: number } | undefined
    this.st.blocks.forEach((x, i) => {
      if (x !== first && !sameBlock(first, x)) return
      const n = this.runOf(list, i)
      // (as many after one part as after another: the part itself, when nobody edited it since)
      if (!best || n > best.n || (n === best.n && this.sameNow(first, x))) best = { bi: i, n }
    })
    // (a block without an id that is no longer the same object: where it was)
    return best ?? (first.t === 'p' || first.t === 'tbl' ? undefined : { bi: empty, n: this.runOf(list, empty) })
  }

  /**
   * how many blocks from `bi` on are blocks of `list`: as many as it holds, unless a collaborator's edit took some away
   * or put others between them (those stay)
   */
  private runOf(list: Block[], bi: number): number {
    // each block of the list stands for one (another part of the same paragraph, after it, is not one of them)
    const left = [...list]
    let n = 0
    for (; bi + n < this.st.blocks.length; n++) {
      const x = this.st.blocks[bi + n]
      const j = left.includes(x) ? left.indexOf(x) : left.findIndex((b) => sameBlock(b, x))
      if (j < 0) break
      left.splice(j, 1)
    }
    return n
  }

  /**
   * table undo / redo, `list` taking the place of the blocks of `from`. A paragraph still in place keeps what it holds
   * now (edited since, maybe by a collaborator, or shown anew). Unless the entry itself wrote it (a pasted table split
   * it: `from` has its first half) and nobody edited it since: it becomes what `list` has, whole again. A block the
   * document holds elsewhere is not put in again.
   */
  private keepCurrent(list: Block[], from: Block[], bi: number, count: number): Block[] {
    // (a paragraph a page break cuts is one, with all its parts, whichever side has it cut)
    const parts = (blocks: Block[], pid: number) => blocks.filter((x): x is Paragraph => x.t === 'p' && x.pid === pid)
    const here = this.st.blocks.slice(bi, bi + count)
    const kept = list.flatMap((b): Block[] => {
      if (b.t !== 'p' || b.pid === undefined) return [b]
      const now = parts(here, b.pid)
      if (!now.length) return [b]
      const was = parts(from, b.pid)
      if (was.length === now.length && !was.includes(b) && was.every((p, k) => this.sameNow(p, now[k]))) return [b]
      // (once for all its parts in `list`)
      return parts(list, b.pid)[0] === b ? now : []
    })
    return notElsewhere(this.st.blocks, bi, count, kept)
  }

  /** counts the edits of paragraphs, here and by collaborators, to tell which came first */
  private tick = 0
  /** paragraph → when a collaborator last changed it */
  private remoteAt = new Map<number, number>()
  /** when a collaborator last changed anything */
  private remoteLast = 0

  /** paragraph a collaborator joined to another → when, their edit of it before that, and the other with its text before the join */
  private joinedTo = new Map<number, { t: number; prior: number; pid: number; text: string }>()
  /**
   * paragraph an edit took away and a collaborator's brought back → when; `lost`: the times it did not come back with all
   * the text it held (the author had not seen it, or brought back an older one), with that text and which of it did
   */
  private back = new Map<number, { t: number; lost: Lost[] }>()
  /** paragraph a collaborator's edit took away → when, and the text it held */
  private went = new Map<number, { t: number; text: string }>()

  /**
   * a collaborator changed these paragraphs (collaboration hook): undo and redo of older edits of them keep what they did.
   * `join`: the edit joined paragraphs (`gone`) to `pid`, which held `text`
   */
  remoteEdit(pids: Iterable<number>, join?: { gone: number[]; pid: number; text: string }) {
    const t = (this.remoteLast = ++this.tick)
    const known = join?.gone.length ? this.inHistory(join.gone) : []
    // (set anew, each map has its oldest first: see `forget`)
    for (const gone of known) {
      this.joinedTo.delete(gone)
      this.joinedTo.set(gone, { t, prior: this.remoteAt.get(gone) ?? 0, pid: join!.pid, text: join!.text })
    }
    for (const pid of pids) {
      this.remoteAt.delete(pid)
      this.remoteAt.set(pid, t)
    }
    this.forget()
  }

  /** paragraph → when a collaborator's edit of it last came in, also one of which nothing was left to do here */
  private sentAt = new Map<number, number>()
  /** a collaborator's edits were of these paragraphs, as they sent them (collaboration hook) */
  touchedBy(pids: number[]) {
    if (!pids.length) return
    const t = ++this.tick
    for (const pid of pids) {
      this.sentAt.delete(pid)
      this.sentAt.set(pid, t)
    }
    this.forget()
  }

  /**
   * Whether undo or redo leaves `e` out: a step that joined or split paragraphs, or went over several, when a
   * collaborator changed one of them since. Their text would be there twice, or go.
   */
  private leftOut(e: Entry): boolean {
    if (e.before.length === 1 && e.after.length === 1) return false
    const at = e.at ?? 0
    const pids = [...e.before, ...e.after].map((p) => p.pid!)
    if (!pids.some((pid) => Math.max(this.sentAt.get(pid) ?? 0, this.remoteAt.get(pid) ?? 0, this.stands.get(pid)?.t ?? 0) > at)) return false
    // (one that gave whole paragraphs another look left all their text)
    const same = !e.keep && e.before.length === e.after.length && e.before.every((p, i) => runsText(p.runs as RRun[]) === runsText(e.after[i].runs as RRun[]))
    // (not known in a paragraph a page break cuts)
    const cut = e.before[1]?.pid === pids[0]
    for (const pid of pids) this.stillStands(pid, at, same ? Infinity : pid === pids[0] && !cut ? Math.max(e.keep?.[0] ?? 0, 0) : 0)
    return true
  }
  /**
   * paragraph → when the last step of it that was left out had been made: it still stands, which the steps before it do
   * not know. `head`: how many characters at its start are certain to be as they knew them
   */
  private stands = new Map<number, { t: number; head: number }>()
  /** whether a step after `e` of its paragraph was left out */
  private stoodSince(e: Entry): boolean {
    return e.before.some((p) => (this.stands.get(p.pid!)?.t ?? 0) > (e.at ?? 0))
  }

  private stillStands(pid: number, t: number, head: number) {
    const was = this.stands.get(pid)
    this.stands.delete(pid)
    this.stands.set(pid, { t: Math.max(t, was?.t ?? 0), head: Math.min(head, was?.head ?? Infinity) })
  }

  /** a collaborator's edit took away paragraphs (collaboration hook), with the text each held */
  tookAway(gone: Map<number, string>) {
    const t = ++this.tick
    for (const pid of this.inHistory(gone.keys())) {
      this.went.delete(pid)
      this.went.set(pid, { t, text: gone.get(pid)! })
    }
  }

  /**
   * A collaborator's edit brought back paragraph `pid` with the text `now` (collaboration hook). It was taken away
   * - by an edit made at the same time: two people joined it, one to the paragraph before it, the other with the one after
   *   it. `had`: which of the text it held here their edit was made from (undefined: not known)
   * - before (`had` null): they undid a join of theirs. It has the text it went with, or an older one.
   */
  cameBack(pid: number, now: string, had: Known | null | undefined) {
    const t = ++this.tick
    const went = this.went.get(pid)
    if (had === null) had = went && { text: went.text, had: stillIn(went.text, now) }
    const lost = this.back.get(pid)?.lost ?? []
    this.went.delete(pid)
    this.back.delete(pid)
    this.back.set(pid, { t, lost: had?.had.every(Boolean) ? lost : [...lost, { t, ...had }] })
  }

  /** whether paragraph `pid` came back since `t` without all the text it held */
  private lostSince(pid: number | undefined, t: number): boolean {
    return !!this.back.get(pid!)?.lost.some((x) => x.t > t)
  }

  /** those of `pids` a step of the history brings back or takes away */
  inHistory(pids: Iterable<number>): Set<number> {
    const want = new Set(pids)
    const out = new Set<number>()
    const look = (e: Entry) => {
      e.group?.forEach(look)
      if (e.whole) look(e.whole)
      for (const list of [e.before, e.after, e.blocks?.before, e.blocks?.after]) for (const b of list ?? []) if (b.t === 'p' && want.has(b.pid!)) out.add(b.pid!)
    }
    if (want.size) for (const e of [...this.history, ...this.future]) look(e)
    return out
  }

  /**
   * Drops what is kept of the collaborators' edits for undo and redo that came before every step of the history: no step
   * needs it. (Not all of it when the collaboration ends: the steps are still there, and undone they keep those edits.)
   */
  private forget() {
    if (!this.remoteAt.size && !this.sentAt.size && !this.stands.size && !this.back.size && !this.joinedTo.size && !this.went.size) return
    // (a step to redo was made after those to undo, and the next one to redo before the others)
    let oldest = Infinity
    for (const e of [...this.history, ...[...this.future].reverse()]) {
      const made = (e.group ?? [e]).find((x) => x.made !== undefined)?.made
      if (made === undefined) continue
      oldest = made
      break
    }
    for (const at of [this.remoteAt, this.sentAt])
      for (const [pid, t] of at) {
        if (t > oldest) break
        at.delete(pid)
      }
    for (const kept of [this.back, this.joinedTo, this.went, this.stands])
      for (const [pid, { t }] of kept) {
        if (t > oldest) break
        kept.delete(pid)
      }
    for (const b of this.back.values()) if (b.lost.length && b.lost[0].t <= oldest) b.lost = b.lost.filter((x) => x.t > oldest)
  }

  /** whether a collaborator changed one of the paragraphs since the entry was last applied */
  private editedSince(e: Entry, list: Paragraph[]): boolean {
    if (!this.remoteAt.size) return false
    const since = e.at ?? 0
    return list.some((p) => {
      const t = p.pid !== undefined ? (this.remoteAt.get(p.pid) ?? 0) : 0
      if (t <= since) return false
      // all they did was to join it to the paragraph before it, and they took that back: it is as the entry left it
      const j = this.joinedTo.get(p.pid!)
      return !(j && j.t === t && j.prior <= since && this.textNow(j.pid) === j.text)
    })
  }

  /**
   * Whether the paragraphs at `pas` are those of `list`, the entry's, as it put them (`sameNow`: nobody edited them
   * since; the worker's reading of what was written may have taken their place, and tell of an object otherwise than
   * what was sent), or hold the text they do, or already the one they go back to in `to`
   */
  private asLeft(pas: string[], list: Paragraph[], to: Paragraph[]): boolean {
    return pas.every((pa, i) => {
      if (this.sameNow(list[i], this.para(pa)!)) return true
      const now = runsText(this.para(pa)!.runs as RRun[])
      return now === runsText(list[i].runs as RRun[]) || to.some((p) => p.pid === list[i].pid && now === runsText(p.runs as RRun[]))
    })
  }

  /** the text of a paragraph in the document (its page-break parts as lines) */
  private textNow(pid: number): string {
    return linesOf(this.locate(pid).map((l) => l.list[l.index]))
  }

  /**
   * What an undo or redo of `e` that brings back `list` puts in the document, `here` being the blocks it takes the place
   * of. One of `list` may be in the document already: a collaborator joined it with the paragraph after it while we joined
   * it to the one before it, and their join kept its id. It is not put in a second time (two paragraphs of one id are one
   * to the engine: the text of one was missing in the file, or it was written as a part of the other): the one that is
   * there is that paragraph as the collaborator left it, what is missing in it is what they deleted. It stays, it is
   * `held`, and `list` comes back without it. Not when their join is not known to have had all of its text: lines we
   * pasted in it that had not reached them are nowhere else (that the same characters stand somewhere says nothing), so
   * it comes back as a new paragraph then. `all`: `list` with those it goes without.
   */
  private coming<T extends Block>(e: Entry, list: T[], here: Block[]): Coming<T> {
    // (no collaborator edited anything since: nothing of it can be there)
    if (this.remoteLast <= (e.made ?? 0)) return { list, all: list, held: [], stayed: new Set() }
    // (they are here again, by us: what a collaborator took them away with is not what they go with next)
    if (this.went.size) for (const b of list) if (b.t === 'p') this.went.delete(b.pid!)
    const taken = new Set(here.map((b) => (b.t === 'p' ? b.pid : undefined)))
    const away = [...new Set<Block>(list)].filter((b) => (b.t === 'p' ? b.pid !== undefined && !taken.has(b.pid) : !here.some((x) => sameBlock(x, b))))
    const standing = this.standing(away)
    if (!standing.size) return { list, all: list, held: [], stayed: new Set() }
    const made = e.made ?? 0
    const fresh = new Map<number, number>()
    const held = new Set<Block>()
    const left = new Set<Block>()
    const stayed = new Set<Block>()
    for (const [b, now] of standing) {
      // (one that never went, the undo did not find it where the entry had it, has no record: it is the one that is there)
      if (b.t === 'p' && this.lostSince(b.pid, made)) {
        if (!fresh.has(b.pid!)) fresh.set(b.pid!, this.nextPid++)
        continue
      }
      if (e.blocks && !(b.t === 'p' && (this.back.get(b.pid!)?.t ?? 0) > made)) {
        stayed.add(b)
        continue
      }
      left.add(b)
      for (const x of now) held.add(x)
    }
    // (the bookmarks, comments and section break of the file's paragraph are with the one that has its id)
    const renamed = (b: T): T => {
      const pid = b.t === 'p' ? fresh.get(b.pid!) : undefined
      return b.t === 'p' && pid !== undefined ? { ...b, ...this.emptyPara(b), pid, ps: b.ps, runs: b.runs, pd: b.pd, sid: b.sid } : b
    }
    const all = list.map(renamed)
    return { list: all.filter((_, i) => !left.has(list[i])), all, held: [...held], stayed }
  }

  /** those of `list` the document holds → its blocks that are them: the parts of a paragraph, wherever it is; a table */
  private standing(list: Block[]): Map<Block, Block[]> {
    const out = new Map<Block, Block[]>()
    if (!list.length) return out
    const paras = new Map<number, Block[]>()
    for (const b of list) if (b.t === 'p' && b.pid !== undefined) paras.set(b.pid, [])
    const others: Block[] = []
    const scan = (blocks: Block[], top: boolean) => {
      for (const b of blocks) {
        if (b.t === 'p') paras.get(b.pid!)?.push(b)
        else {
          if (top) others.push(b)
          if (b.t === 'tbl' && paras.size) for (const r of b.rows) for (const c of r.cells) scan(c.blocks, false)
        }
      }
    }
    scan(this.st.blocks, true)
    for (const b of list) {
      const now = b.t === 'p' ? (paras.get(b.pid!) ?? []) : others.filter((x) => sameBlock(x, b))
      if (now.length) out.set(b, now)
    }
    return out
  }

  /**
   * The parts a page break cuts off the last of the `n` blocks at `pa`, where an undo or redo puts `list`: they go to the
   * paragraph that ends it (see `followParts`)
   */
  private partsAfter(pa: string, n: number, list: Block[]): Paragraph[] {
    const c = this.container(pa)
    const ours = c?.list[c.at + n - 1]
    const last = list[list.length - 1]
    const out: Paragraph[] = []
    if (!c || !last || ours?.t !== 'p' || ours.pid === undefined || sameBlock(ours, last)) return out
    for (let i = c.at + n; i < c.list.length; i++) {
      const b = c.list[i]
      if (b.t !== 'p' || !b.pb || b.pid !== ours.pid) break
      out.push(b)
    }
    return out
  }

  /**
   * An entry that was applied without the blocks a collaborator held, about to be taken back: as it was applied, while
   * those are as they were then (the document goes back to what it was before), else whole, when they are what the entry
   * has by now (the collaborator undid their edit). Undefined: they changed otherwise, the entry is given up.
   */
  private resumed(e: Entry, side: 'before' | 'after'): Entry | undefined {
    if (!e.whole || !e.held) return e
    const same = (a: Block | undefined, b: Block) => !!a && sameBlock(a, b) && (a.t !== 'p' || sameContent(a, b as Paragraph))
    const { held, rest } = e
    const now = [...new Set([...this.standing(held).values()].flat())]
    if (now.length === held.length && now.every((b, i) => same(b, held[i]))) return e
    const list: Block[] = (e.whole.blocks ?? e.whole)[side]
    const pa = this.whereNow(list, '')
    const at = pa !== undefined ? this.container(pa) : undefined
    if (!at || !list.every((b, i) => same(at.list[at.at + i], b))) return undefined
    if (rest) {
      // (the last one is one they held: with the parts after it as they were, not those of the paragraph they joined)
      const last = list[list.length - 1]
      const parts: Block[] = []
      for (let i = at.at + list.length; i < at.list.length && sameBlock(at.list[i], last); i++) parts.push(at.list[i])
      if (parts.length !== rest.length || !parts.every((p, i) => p.t === 'p' && sameContent(p, rest[i]))) return undefined
    }
    return { ...e.whole, at: ++this.tick }
  }

  /**
   * The entry for the other stack, once `side` of `e` was put in the document as `back` says (see `coming`), in place of
   * `was`; `rest`: see `Entry.rest`
   */
  private applied(e: Entry, side: 'before' | 'after', back: Coming<Block>, was: Block[], rest?: Paragraph[]): Entry {
    const whole = e.whole ?? e
    const at = ++this.tick
    const other = side === 'before' ? 'after' : 'before'
    const put = (x: Entry, list: Block[], from?: Block[]): Entry => {
      const lists = { [side]: list, ...(from ? { [other]: from } : {}) }
      return x.blocks ? { ...x, blocks: { ...x.blocks, ...lists }, at } : { ...x, ...lists, at }
    }
    if (back.held.length) return { ...put(e, back.list, was), whole: put(whole, back.all), held: back.held, rest }
    if (back.list !== (e.blocks ?? e)[side]) return put(whole, back.list)
    whole.at = at
    return whole
  }

  /**
   * Puts the paragraphs of `side` of an entry in place of those at `pas`, for undo and redo; returns the entry for the
   * other stack, undefined when nothing of it can come back
   */
  private bring(e: Entry, side: 'before' | 'after', pas: string[]): Entry | undefined {
    const list = e[side]
    const now = pas.map((pa) => this.para(pa)!)
    const last = list[list.length - 1]
    const parts = this.partsAfter(pas[0], pas.length, list)
    const back = this.coming(e, list, now)
    if (!back.list.length && list.length) return undefined
    // (the parts after a paragraph that does not come back are in the one the document holds)
    const gone = back.held.some((b) => sameBlock(b, last))
    const cut = gone ? parts : []
    // (nor does the caret go where it was in such a paragraph: something else stands there)
    const end = shiftPa(pas[0], back.list.length - 1)
    const within = (p: Pos): Pos => (back.held.length && this.cmp(p.pa, end) > 0 ? { pa: end, o: plen(back.list[back.list.length - 1].runs as RRun[]) } : p)
    const sel = moveSel(side === 'before' ? e.selBefore : e.selAfter, e.pas[0], pas[0])
    this.replace([...pas, ...cut.map((_, i) => shiftPa(pas[0], pas.length + i))], back.list, { a: within(sel.a), f: within(sel.f) }, { history: false, label: side === 'before' ? 'undo' : 'redo', want: true, keep: back.list === list && !cut.length ? e.keep : overAll(e) })
    return this.applied(e, side, back, [...now, ...cut], gone ? parts : undefined)
  }

  /** the same for top-level blocks, those of `side` in place of the `n` at `bi` */
  private bringBlocks(e: Entry, side: 'before' | 'after', bi: number, n: number): Entry {
    const { [side]: list, [side === 'before' ? 'after' : 'before']: from } = e.blocks!
    const now = this.st.blocks.slice(bi, bi + n)
    const last = list[list.length - 1]
    const parts = n ? this.partsAfter(String(bi), n, list) : []
    const back = this.coming(e, list, now)
    const gone = !!last && back.held.some((b) => sameBlock(b, last))
    const cut = gone ? parts : []
    // (converted again, as a paragraph's undo is, and as a collaborator's copy converts what the undo brings: the
    // paragraphs the step held may never have been, a paste's runs as the clipboard gave them)
    const next = this.keepCurrent(back.list, from, bi, n).filter((b) => !back.stayed.has(b))
    this.replaceBlocks(bi, n + cut.length, next, side === 'before' ? e.selBefore : e.selAfter, false, true)
    return this.applied(e, side, back, [...now, ...cut], gone ? parts : undefined)
  }

  /**
   * Whether the text undo or redo of `e` takes out of its paragraph (`from` → `to`) is in the one that is there: a
   * collaborator's edit may have brought it back without that text since, and the same characters in it are another's then
   */
  private holds(e: Entry, from: Paragraph, to: Paragraph): boolean {
    const base = runsText(from.runs as RRun[])
    const mine = textDiff(base, runsText(to.runs as RRun[]))
    if (!mine?.del) return true
    return !this.back.get(from.pid!)?.lost.some((x) => {
      if (x.t <= (e.at ?? 0)) return false
      const at = x.text === undefined ? undefined : placeAfter(base, x.text, mine.at, mine.del)
      return at === undefined || !x.had!.slice(at, at + mine.del).every(Boolean)
    })
  }

  /**
   * Undo / redo of an entry whose paragraph a collaborator changed since: the paragraph does not go back to what it was
   * (their text would go with it). What the entry typed or deleted is taken back in the paragraph as it is now; where
   * it cannot be told from their change (the same characters, several paragraphs, a look only) the entry is given up.
   * Returns the entry for the other stack: it brings back the paragraph as it is now.
   */
  private rebased(e: Entry, pas: string[], from: Paragraph[], to: Paragraph[]): Entry | undefined {
    const cur = pas.length === 1 && from.length === 1 && to.length === 1 && to[0].pid === from[0].pid ? this.para(pas[0]) : undefined
    if (!cur) return undefined
    // (where a step left out changed the paragraph, or after it, the text may be another's; and so for the steps before this one)
    const left = this.stands.get(cur.pid!)
    const mine = left && textDiff(runsText(from[0].runs as RRun[]), runsText(to[0].runs as RRun[]))
    if (mine) this.stillStands(cur.pid!, left.t, mine.at)
    if (!this.holds(e, from[0], to[0]) || (mine && this.stoodSince(e) && mine.at + Math.max(mine.del, 1) > left.head)) return undefined
    const r = rebaseRuns(cur.runs as RRun[], from[0].runs as RRun[], to[0].runs as RRun[])
    if (!r) return undefined
    const next: Paragraph = { ...cur, runs: r.runs as Paragraph['runs'], edited: true }
    const at = { pa: pas[0], o: r.at }
    const sel = { a: at, f: at }
    this.replace(pas, [next], sel, { history: false, label: 'undo', want: true, keep: overAll(e) })
    return { ...e, pas, selBefore: sel, selAfter: sel, at: ++this.tick, keep: overAll(e) }
  }

  /** after a batch: the caret or selection at `sel`, the state told */
  private shown(sel: Sel) {
    this.pendingSel = sel
    this.emitState(sel)
  }

  // the state published while an entry is applied comes before its move to the other stack: publish again after
  undo() {
    this.undoStep()
    this.moving = undefined
    this.forget()
    this.onHistory?.(this.canUndo, this.canRedo)
  }

  dropRedo() {
    this.future.pop()
    this.onHistory?.(this.canUndo, this.canRedo)
  }

  redo() {
    this.redoStep()
    this.moving = undefined
    this.forget()
    this.onHistory?.(this.canUndo, this.canRedo)
  }

  private undoStep() {
    const top = this.history.pop()
    const e = top && this.resumed(top, 'after')
    if (!e) return
    if (e.group) {
      if (e.style) this.restyle(e.style.id, e.style.undo)
      // its parts, last first, each through the usual path
      this.batched(() => {
        for (const part of [...e.group!].reverse()) {
          this.history.push(part)
          const n = this.future.length
          this.undoStep()
          if (this.future.length > n) this.future.pop()
        }
      })
      this.future.push(e)
      this.shown(e.selBefore)
      return
    }
    if (e.style) this.restyle(e.style.id, e.style.undo)
    if (e.page) this.repage(e.page.undo)
    if (e.hf) this.rehf(e.hf.undo)
    if (e.blocks && !this.readyBlocks(e, 'before')) return
    if (e.blocks) {
      const at = this.placeOf(e.blocks.after, e.blocks.bi)
      // the blocks were removed by a collaborator: nothing left to undo
      if (!at) return
      // (what comes back never comes between the parts of a paragraph a page break cuts, as when its text was left out)
      if (!at.n) while (this.st.blocks[at.bi]?.t === 'p' && samePara(this.st.blocks[at.bi - 1], this.st.blocks[at.bi] as Paragraph)) at.bi++
      this.future.push(this.bringBlocks(e, 'before', at.bi, at.n))
      return
    }
    // a style on its own: no paragraph changed with it
    if (!e.pas.length) return this.styleOnly(e, this.future, e.selBefore)
    if (this.leftOut(e)) return
    const at = this.whereNow(e.after, e.pas[0], e.part, e.pas[0])
    if (at === undefined) return
    const pasAfter = e.after.map((_, i) => shiftPa(at, i))
    // a collaborator changed these paragraphs' structure meanwhile: drop the entry
    if (pasAfter.some((pa, i) => this.para(pa)?.pid !== e.after[i].pid)) return
    if (this.stoodSince(e) || this.editedSince(e, e.after) || !this.asLeft(pasAfter, e.after, e.before)) {
      const cur = pasAfter.map((pa) => this.para(pa)!)
      const back = this.rebased(e, pasAfter, e.after, e.before)
      if (back) this.future.push({ ...back, before: [this.para(pasAfter[0])!], after: cur })
      return
    }
    const done = this.bring(e, 'before', pasAfter.length ? pasAfter : [at])
    if (done) this.future.push(done)
  }

  private redoStep() {
    const top = this.future.pop()
    const e = top && this.resumed(top, 'before')
    if (!e) return
    if (e.group) {
      if (e.style) this.restyle(e.style.id, e.style.redo)
      this.batched(() => {
        for (const part of e.group!) {
          this.future.push(part)
          const n = this.history.length
          this.redoStep()
          if (this.history.length > n) this.history.pop()
        }
      })
      this.history.push(e)
      this.shown(e.selAfter)
      return
    }
    if (e.style) this.restyle(e.style.id, e.style.redo)
    if (e.page) this.repage(e.page.redo)
    if (e.hf) this.rehf(e.hf.redo)
    if (e.blocks && !this.readyBlocks(e, 'after')) return
    if (e.blocks) {
      const at = this.placeOf(e.blocks.before, e.blocks.bi)
      if (!at) return
      this.history.push(this.bringBlocks(e, 'after', at.bi, at.n))
      return
    }
    if (!e.pas.length) return this.styleOnly(e, this.history, e.selAfter)
    if (this.leftOut(e)) return
    const at = this.whereNow(e.before, e.pas[0], e.part, e.pas[0])
    if (at === undefined) return
    const pasNow = e.before.map((_, i) => shiftPa(at, i))
    if (pasNow.some((pa, i) => this.para(pa)?.pid !== e.before[i].pid)) return
    if (this.stoodSince(e) || this.editedSince(e, e.before) || !this.asLeft(pasNow, e.before, e.after)) {
      const cur = pasNow.map((pa) => this.para(pa)!)
      const again = this.rebased(e, pasNow, e.before, e.after)
      if (again) this.history.push({ ...again, before: cur, after: [this.para(pasNow[0])!] })
      return
    }
    const done = this.bring(e, 'after', pasNow)
    if (done) this.history.push(done)
  }

  /** undo / redo of an entry that only changed a style: it moves to the other stack, the toolbar follows */
  private styleOnly(e: Entry, to: Entry[], sel: Sel) {
    to.push(e)
    this.emitState(this.input.sel() ?? sel)
  }

  get canUndo() {
    return this.history.length > 0
  }
  get canRedo() {
    return this.future.length > 0
  }

  // ---------------------------------------------------------------- formatting

  pendingStyle(): Partial<RRun> | undefined {
    return this.pend ? ({ s: this.pend.s, d: this.pend.d } as Partial<RRun>) : undefined
  }

  clearPending() {
    this.pend = null
  }

  /** its style, and which look that has by now */
  styleKey(p: Paragraph): string {
    const id = p.sid || (this.styles.find((x) => x.canon === 'normal')?.id ?? '')
    return `${id}:${this.changedAt.get(id) ?? 0}`
  }

  private selectedParas(sel: Sel): { pas: string[]; s: { pa: string; o: number }; e: { pa: string; o: number } } | null {
    const [s, e] = ordered(this, sel)
    const whole = this.wholeRange(s, e)
    const pas = whole ? this.parasIn(...whole) : s.pa === e.pa ? (this.para(s.pa) ? [s.pa] : null) : this.span(s.pa, e.pa)
    return pas ? { pas, s, e } : null
  }

  /**
   * The paragraphs a paragraph command (alignment, style, list, indent) changes. A triple click, or Shift+↓ from the
   * start of a line, ends the selection at the start of the next paragraph: nothing of that one is selected. (All of
   * the document is, an empty last paragraph too.)
   */
  private commandParas(sel: Sel): string[] | null {
    const r = this.selectedParas(sel)
    if (!r) return null
    return this.withParts(r.pas.length > 1 && !r.e.o && !this.input.selectingAll ? r.pas.slice(0, -1) : r.pas)
  }

  /**
   * `pas` with the other parts of those a page break cuts: they are one paragraph, with one format in the file, that of
   * its first part.
   */
  private withParts(pas: string[]): string[] {
    const out: string[] = []
    const pid = (pa: string) => this.para(pa)?.pid
    pas.forEach((pa, i) => {
      const id = pid(pa)
      // (the parts between two of `pas` are among them)
      const from = out.length
      if (!i || pid(pas[i - 1]) !== id) for (let at = shiftPa(pa, -1); path(at).at(-1)! >= 0 && pid(at) === id; at = shiftPa(at, -1)) out.splice(from, 0, at)
      out.push(pa)
      if (i === pas.length - 1 || pid(pas[i + 1]) !== id) for (let at = shiftPa(pa, 1); pid(at) === id; at = shiftPa(at, 1)) out.push(at)
    })
    return out
  }

  format(s: Partial<RunStyle>, d: RunSet, opts: { want?: boolean; fit?: (run: RRun, d: object) => object } = {}) {
    const sel = this.input.sel()
    if (!sel) return
    s = everyScript(s)
    if (collapsed(sel)) {
      this.pend = { s: { ...(this.pend?.s ?? {}), ...s }, d: { ...(this.pend?.d ?? {}), ...d }, at: this.input.placed(sel).a }
      this.input.restore(sel)
      this.emitState(sel)
      return
    }
    const r = this.selectedParas(sel)
    if (!r) return
    const next = r.pas.map((pa, i) => {
      const p = this.para(pa)!
      const a = i === 0 ? r.s.o : 0
      const b = i === r.pas.length - 1 ? r.e.o : plen(p.runs as RRun[])
      return this.withRuns(p, formatRange(p.runs as RRun[], a, b, s, d, opts.fit))
    })
    this.replace(r.pas, next, sel, { label: 'format', want: opts.want })
  }

  /** every run a point larger or smaller than it is, by its own size (Ctrl+] and Ctrl+[ of Word) */
  growFont(d: 1 | -1) {
    const sel = this.input.sel()
    const base = this.state()?.sz
    const next = (sz: number) => Math.max(1, Math.min(400, sz + d))
    if (!sel || base === undefined) return
    if (collapsed(sel)) return this.setSize(next(base))
    const r = this.selectedParas(sel)
    if (!r) return
    const paras = r.pas.map((pa, i) => {
      const p = this.para(pa)!
      const own = p.markSz ?? this.defaultSz ?? base
      return this.withRuns(p, mapRange(p.runs as RRun[], i === 0 ? r.s.o : 0, i === r.pas.length - 1 ? r.e.o : plen(p.runs as RRun[]), (x) => {
        if (!untaken(x)) return x
        const sz = next((x.s ? wholeLook(x.s as RunStyle).sz : undefined) ?? own)
        return formatted(x, everyScript({ sz }), { sz })
      }))
    })
    this.replace(r.pas, paras, sel, { label: 'format' })
  }

  toggle(key: 'b' | 'i' | 'u' | 'strike') {
    const st = this.state()
    const on = !(st && st[key])
    if (key === 'u') this.format({ u: on ? 'single' : 'none' }, { u: on ? 'single' : 'none' })
    else this.format({ [key]: on }, { [key]: on })
  }

  /** superscript or subscript on; off, also where the text has it from its style */
  toggleScript(kind: 'sup' | 'sub') {
    const on = this.state()?.va !== kind
    this.format({ va: on ? kind : undefined }, { va: on ? kind : 'baseline' })
  }

  setFont(name: string) {
    this.format({ font: cssFont(name) }, { font: name })
  }

  setSize(sz: number) {
    this.format({ sz }, { sz })
  }

  /** null: the automatic color, also on text whose style has one */
  setColor(c: string | null) {
    this.format({ color: c ?? undefined }, { color: c ?? 'auto' })
  }

  /** null: no highlight, also on text whose style has one */
  setHighlight(c: string | null) {
    this.format({ hl: c ?? undefined, shd: undefined }, { hl: c ?? 'none' })
  }

  clearFormat() {
    this.format({ b: false, i: false, u: 'none', strike: false, hl: undefined, shd: undefined }, { b: false, i: false, u: 'none', strike: false, color: null, hl: null, va: null }, { want: true })
  }

  setPara(patch: ParaDirty, optimistic: Partial<ParaStyle> = {}, sel = this.input.sel()) {
    if (!sel) return
    const pas = this.commandParas(sel)
    if (!pas) return
    const next = pas.map((pa) => {
      const p = this.para(pa)!
      const pd = { ...(patch.style !== undefined ? restyled(p, patch.style) : p.pd), ...patch }
      // (a multiple of the line height: a height in points given before is gone)
      if (patch.line !== undefined && !patch.lineRule) delete pd.lineRule
      return { ...p, pd, ps: { ...p.ps, ...optimistic }, edited: true, sid: patch.style ?? p.sid }
    })
    this.replace(pas, next, sel, { label: 'para', want: true })
  }

  /**
   * The paragraphs a command on `sel` is for, and their indents and spacing: what they do not share is not there.
   * For a dialog, which gives them back to `setShape`.
   */
  paraShape(sel = this.input.sel()): { paras: { pa: string; pid?: number }[]; shape: Partial<ParaShape> } | null {
    const pas = sel && this.commandParas(sel)
    if (!pas?.length) return null
    // (of a part after a column break the file has no first line and no space above: they are those of the first part)
    const [first, ...rest] = pas.map((pa) => shapeOf(this.lead(pa)!))
    const shape: Partial<ParaShape> = { ...first }
    for (const x of rest) for (const k of Object.keys(first) as (keyof ParaShape)[]) if (typeof x[k] === 'number' ? Math.abs(x[k] - Number(first[k])) > 0.02 : x[k] !== first[k]) delete shape[k]
    return { paras: pas.map((pa) => ({ pa, pid: this.para(pa)!.pid })), shape }
  }

  /**
   * Gives paragraphs the indents and spacing of `set`, what it does not say staying as each has it. They are found
   * where they are now (a dialog was open meanwhile, and another person may have typed above them).
   */
  setShape(paras: { pa: string; pid?: number }[], set: Partial<ParaShape> | ((p: Paragraph) => Partial<ParaShape>)) {
    const places = this.places()
    const pas: string[] = []
    const next: Paragraph[] = []
    for (const { pa: was, pid } of paras) {
      const at = this.para(was)?.pid === pid ? was : pid === undefined ? undefined : places.get(pid)?.find((l) => !pas.includes(l.pa))?.pa
      const p = at === undefined ? undefined : this.para(at)
      if (at === undefined || !p) continue
      const lead = this.lead(at)!
      const pd = shaped(lead, typeof set === 'function' ? set(lead) : set)
      if (!Object.keys(pd).length) continue
      const { line, lineRule, ...rest } = pd
      const said: AutoSpaced = { ...(rest as Partial<ParaStyle>), ...(pd.before !== undefined ? { beforeAuto: undefined } : {}), ...(pd.after !== undefined ? { afterAuto: undefined } : {}) }
      const ps: ParaStyle = { ...p.ps, ...said, ...(line ? { line, lineRule: lineRule ?? 'auto' } : {}) }
      pas.push(at)
      next.push({ ...p, pd: { ...p.pd, ...pd }, ps, edited: true })
    }
    const sel = this.input.sel()
    if (pas.length) this.replace(pas, next, sel ?? { a: { pa: pas[0], o: 0 }, f: { pa: pas[0], o: 0 } }, { label: 'para', want: true })
  }

  /** "Add space before" (or after) the paragraphs selected, and "Remove…" where the first of them has some */
  toggleSpace(side: 'before' | 'after') {
    const at = this.paraShape()
    if (!at) return
    const off = shapeOf(this.lead(at.paras[0].pa)!)[side] > 0
    // (one that has space already keeps its own)
    this.setShape(at.paras, (p) => (off ? { [side]: 0 } : shapeOf(p)[side] > 0 ? {} : { [side]: ADDED_SPACE }))
  }

  /** Host API setter; the built-in toolbar retains toggleList. */
  setList(kind: 'bullet' | 'number' | null) {
    const sel = this.input.sel()
    const pas = sel && this.commandParas(sel)
    if (!pas || pas.every((pa) => {
      const p = this.lead(pa)
      return (p?.pd?.list ?? p?.lst ?? 'none') === (kind ?? 'none')
    })) return
    this.setPara({ list: kind ?? 'none', ilvl: kind ? 0 : undefined }, {}, sel)
  }

  toggleList(kind: 'bullet' | 'number') {
    const sel = this.input.sel()
    if (!sel) return
    const pas = this.commandParas(sel)
    if (!pas) return
    const all = pas.every((pa) => listOf(this.lead(pa)) === kind)
    this.setPara({ list: all ? 'none' : kind, ilvl: all ? undefined : 0 }, {}, sel)
  }

  indent(dir: 1 | -1, sel = this.input.sel()) {
    if (!sel) return
    const pas = this.commandParas(sel)
    if (!pas) return
    const next = pas.map((pa) => {
      const p = this.para(pa)!
      const lead = this.lead(pa)!
      const item = listOf(lead)
      const was = item ? levelOf(lead) : (lead.ps.indL ?? 0)
      const now = item ? Math.max(0, Math.min(8, was + dir)) : dir < 0 ? Math.min(was, Math.max(0, was - 36)) : Math.max(0, was + 36)
      if (now === was) return p
      const pd: ParaDirty = { ...(p.pd ?? {}), [item ? 'ilvl' : 'indL']: now }
      return { ...p, pd, ps: item ? p.ps : { ...p.ps, indL: now }, edited: true }
    })
    // (none can go further: that is no step to undo)
    if (next.every((p, i) => p === this.para(pas[i]))) return
    this.replace(pas, next, sel, { label: 'para', want: true })
  }

  /**
   * The caret was moved while the view was yet to draw an edit (or the worker's answer to one): once drawn, the caret
   * goes to where it was moved, not back to where the edit left it. null: a select-all, put back by `repair`.
   */
  moved(sel: Sel | null) {
    if (!this.pendSel) return
    this.pendingSel = sel
    this.pendingNoRefocus = false
  }

  /** Moves the caret (or selection); when that place is not drawn, the view goes there. */
  private moveTo(sel: Sel) {
    if (this.input.restore(sel)) return this.moved(sel)
    this.pendingSel = sel
    this.pendingNoRefocus = false
    this.changed()
  }

  tab(sel: Sel, shift: boolean): boolean {
    if (sel.f.pa.includes('.')) {
      // move between table cells (Tab on the last cell adds a row)
      const [bi, ri, ci] = sel.f.pa.split('.').map(Number)
      const t = this.st.blocks[bi] as Table
      const cells = t.rows.flatMap((r, i) => (isHidden(r) && i !== ri ? [] : r.cells.map((_, j) => [i, j] as [number, number])))
      // the first paragraph of a cell that takes text (a cell may start with a table, or hold nothing to type in)
      const target = ([i, j]: [number, number]) => t.rows[i].cells[j].blocks.map((_, b) => `${bi}.${i}.${j}.${b}`).find((pa) => this.takesCaret(pa))
      const step = shift ? -1 : 1
      let k = cells.findIndex(([i, j]) => i === ri && j === ci) + step
      if (k >= cells.length) {
        this.tableOp('rowBelow')
        return true
      }
      while (cells[k] && !target(cells[k])) k += step
      // (none of the cells after this one takes text: the caret stays)
      if (k >= cells.length) return true
      // (Shift+Tab in the first cell selects its text)
      const pa = target(cells[k] ?? [ri, ci])
      const p = pa && this.para(pa)
      if (p) this.moveTo({ a: { pa, o: 0 }, f: { pa, o: plen(p.runs as RRun[]) } })
      return true
    }
    if (!listOf(this.lead(sel.a.pa)) && !holdsParas(this, sel)) return false
    this.indent(shift ? -1 : 1, sel)
    return true
  }

  /** the first part of the paragraph at `pa`: of one a page break cuts, only it says that it is a list item (see `Paragraph.lst`) */
  private lead(pa: string): Paragraph | undefined {
    while (this.afterBreak(pa)) pa = shiftPa(pa, -1)
    return this.para(pa)
  }

  /** the block at `pa` is a part of a paragraph a page break cuts, after another: what is before it is the break */
  private afterBreak(pa: string): boolean {
    const before = shiftPa(pa, -1)
    return path(before).at(-1)! >= 0 && this.para(before)?.pid === this.para(pa)?.pid
  }

  backspaceAtStart(pa: string, p: Paragraph): boolean {
    if (this.afterBreak(pa)) return false
    if (!listOf(p)) {
      // at the start of a table's first cell: the empty paragraph before the table goes
      const bi = path(pa)[0]
      return this.startsTable(pa, bi) && this.dropBeforeTable(bi - 1)
    }
    this.setPara({ list: 'none' }, {}, { a: { pa, o: 0 }, f: { pa, o: 0 } })
    return true
  }

  /** Delete at the end of a paragraph nothing follows in its place: an empty one before a table goes */
  deleteAtEnd(pa: string): boolean {
    return !pa.includes('.') && this.dropBeforeTable(Number(pa))
  }

  /**
   * Whether the block at `bi` is a paragraph with nothing in it and nothing that goes with it: no text or object, no page
   * break before it, bookmark, comment range or section break. (Not a part of a paragraph a page break cuts.)
   */
  private isEmptyPara(bi: number): boolean {
    const p = this.st.blocks[bi]
    const prev = this.st.blocks[bi - 1]
    const next = this.st.blocks[bi + 1]
    if (p?.t !== 'p' || p.pid === undefined || p.ro || !blankPara(p) || (prev?.t === 'p' && prev.pid === p.pid)) return false
    return !p.pb && !p.br && !p.end && !p.holds && !p.bm?.length && next?.t !== 'sect'
  }

  /**
   * Takes out the empty paragraph at block `bi` where a table follows it, the caret into the table. Not where another
   * table is before it (the two would be one), nor while suggesting.
   */
  private dropBeforeTable(bi: number): boolean {
    if (this.st.blocks[bi + 1]?.t !== 'tbl' || this.st.blocks[bi - 1]?.t === 'tbl' || this.tracking || !this.isEmptyPara(bi)) return false
    const to = this.cellPa(bi + 1)
    if (!to) return false
    const at = { pa: shiftPaBlock(to, -1), o: 0 }
    this.replaceBlocks(bi, 1, [], { a: at, f: at })
    return true
  }

  /**
   * Enter at the very start of a table that begins the document: a paragraph above the table, as in Word. (Nothing else
   * leads there. Below a table inside the first cell it is an Enter like any other.)
   */
  enterAtStart(pa: string): boolean {
    if (!this.startsTable(pa, 0)) return false
    const tpl = (this.st.blocks.find((b) => b.t === 'p' && b.pid !== undefined && !b.ro) as Paragraph | undefined) ?? this.para(pa)!
    const at = { pa: '0', o: 0 }
    // (suggesting: the paragraph is inserted, as by any Enter)
    const p = this.emptyPara(tpl)
    this.replaceBlocks(0, 0, [this.tracking ? { ...p, end: this.mark() } : p], { a: at, f: at })
    return true
  }

  /** Enter in an empty list item goes one level out, and at the first level ends the list (Word, Docs) */
  enterAtEmpty(pa: string, p: Paragraph): boolean {
    if (!listOf(p) || this.afterBreak(pa)) return false
    const at = { a: { pa, o: 0 }, f: { pa, o: 0 } }
    const end = { pa, o: plen(p.runs as RRun[]) }
    // (a task item with nothing but its box keeps it on the way out, and loses it with the list)
    if (levelOf(p) > 0) this.indent(-1, { a: end, f: end })
    else if (p.runs.length) this.replace([pa], [{ ...this.withRuns(p, []), pd: { ...p.pd, list: 'none' }, caret: p.runs[0] }], at, { label: 'para', want: true })
    else this.setPara({ list: 'none' }, {}, at)
    return true
  }

  taskBox(p: Paragraph): RRun[] {
    if (this.client.info?.imported !== 'markdown' || !listOf(p) || p.code !== undefined) return []
    // (as `saveMarkdown` knows it)
    const n = /^[☐☑]( |$)/.exec(runsText(p.runs as RRun[]))?.[0].length ?? 0
    return splitRuns(p.runs as RRun[], n)[0].map(({ tc: _tc, cm: _cm, ...r }) => ({ ...r, text: r.text!.replace('☑', '☐') }) as RRun)
  }

  /** a code block is one paragraph: its lines are line breaks */
  keepsLines(p: Paragraph): boolean {
    return p.code !== undefined
  }

  /** Enter on the empty last line of a code block: that line goes, a paragraph of the default style follows the block */
  leaveLines(pa: string, p: Paragraph): boolean {
    const len = plen(p.runs as RRun[])
    const [a, b] = this.split(p, deleteRange(p.runs as RRun[], len - 1, len), [], true)
    const out: Paragraph = { ...b, pd: { ...(b.pd ?? {}), style: '', mark: { bare: true } }, sid: undefined, caret: undefined }
    delete out.code
    const next = shiftPa(pa, 1)
    this.replace([pa], [a, out], { a: { pa: next, o: 0 }, f: { pa: next, o: 0 } }, { label: 'enter', keep: [len - 1, 0] })
    return true
  }

  /**
   * The notes with a mark of their own (`own`): their references show nothing, the mark is the text after. It is what the
   * file had there where that still stands, else (the mark was edited) the text of its run or runs up to a space.
   */
  noteMarks(p: Paragraph): NoteMark[] {
    const out: NoteMark[] = []
    let at = 0
    p.runs.forEach((r, i) => {
      const o = at
      at += plen([r as RRun])
      if (r.t !== 'ref' || r.own === undefined) return
      let text = ''
      const live: boolean[] = []
      for (let k = i + 1; k < p.runs.length; k++) {
        const x = p.runs[k]
        if (x.t !== 'text' || (x.s.va !== 'sup' && !(r.src && x.src?.[0] === r.src[0] && x.src[1] === r.src[1]))) break
        text += x.text
        for (let n = x.text.length; n > 0; n--) live.push(x.tc?.k !== 'del')
      }
      const mark = r.own && text.startsWith(r.own) ? r.own : /^\S*/.exec(text)![0]
      if (mark) out.push({ at: o, end: o + 1 + mark.length, live: live.slice(0, mark.length).flatMap((on, k) => (on ? [o + 1 + k] : [])) })
    })
    return out
  }

  /** ArrowRight after the last character of a table leaves it, as ArrowDown does */
  arrow(sel: Sel, dir: 1 | -1): boolean {
    if (dir !== 1 || !sel.a.pa.includes('.')) return false
    const [bi, ri, ci, pi] = path(sel.a.pa)
    const t = this.st.blocks[bi]
    const p = this.para(sel.a.pa)
    if (t?.t !== 'tbl' || !p || sel.a.o < plen(p.runs as RRun[]) || !t.rows.slice(ri + 1).every(isHidden)) return false
    const row = t.rows[ri]
    if (ci !== row.cells.length - 1 || pi !== row.cells[ci].blocks.length - 1) return false
    const after = String(bi + 1)
    if (!this.para(after)) return false
    this.moveTo({ a: { pa: after, o: 0 }, f: { pa: after, o: 0 } })
    return true
  }

  /**
   * Copy / cut: the clipboard gets the paragraphs as the model has them (list items, headings, runs), not the page's DOM
   * (which holds the list markers as text and the colors as computed), as HTML and plain text for other programs and
   * documents; the paragraphs themselves are kept for a paste back into this one (own-clipboard.ts). TeX formulas go as
   * MathML holding their TeX (pasted back as formulas) and as their source in the plain text. Of several cells it gets the
   * ones selected, as a table (the browser's own copy has every cell between the two ends).
   */
  copy(sel: Sel, data: DataTransfer, cut: boolean): boolean {
    const clip = this.clipOf(sel)
    if (!clip) return false
    clip.cut = cut
    this.write(clip, data)
    if (cut) this.remove(sel)
    return true
  }

  private clips = new Clipboard()

  /** what is copied from a Markdown file, with the titles of its links and pictures (see markdown/titles) */
  private withTitles(blocks: Block[]): Block[] {
    const titles = this.client.info?.titles
    if (!titles) return blocks
    const of = (r: Inline): Inline => {
      if ((r.t !== 'text' && r.t !== 'img') || !r.mk) return r
      const said = r.mk.split(' ').flatMap((id) => titles[id.split('~', 1)[0]] ?? [])
      return said.length ? { ...r, mk: `${r.mk} ${said.join(' ')}` } : r
    }
    return blocks.map((b) =>
      b.t === 'p' ? { ...b, runs: b.runs.map(of) } : b.t === 'tbl' ? { ...b, rows: b.rows.map((row) => ({ ...row, cells: row.cells.map((c) => ({ ...c, blocks: this.withTitles(c.blocks) })) })) } : b,
    )
  }

  /** the words of what is selected, and the notes it calls (see `count.ts`); undefined: nothing is */
  count(sel: Sel, known: WeakMap<Block, Count>): Count | undefined {
    if (collapsed(sel)) return undefined
    const [s, e] = ordered(this, sel)
    const whole = this.wholeRange(s, e)
    if (whole) return tally(this.st.blocks.slice(whole[0], whole[1] + 1), known)
    const r = this.cellRange(sel)
    if (r && r.cells > 1) return tally(cellsIn(r.t, r.rect).flatMap((c) => c.cell.blocks), known)
    const [a, b] = [path(s.pa)[0], path(e.pa)[0]]
    // (the blocks between the two ends are whole: only those of the ends are read by paragraph)
    const ends = a === b ? this.parasIn(a, a) : [...this.parasIn(a, a), ...this.parasIn(b, b)]
    const [from, to] = [ends.indexOf(s.pa), ends.lastIndexOf(e.pa)]
    if (from < 0 || to < from) return undefined
    const cut = ends.slice(from, to + 1).map((pa): Block => {
      const p = this.para(pa)!
      return (pa !== s.pa || !s.o) && (pa !== e.pa || e.o >= plen(p.runs as RRun[])) ? p : { ...p, runs: sliceRunsOf(p, pa === s.pa ? s.o : 0, pa === e.pa ? e.o : plen(p.runs as RRun[])) }
    })
    return tally(a === b ? cut : [...cut, ...this.st.blocks.slice(a + 1, b)], known)
  }

  /** what `sel` takes, as the document holds it */
  private clipOf(sel: Sel): Clip | undefined {
    const [s, e] = ordered(this, sel)
    const end = (): Paragraph => ({ t: 'p', ps: {}, runs: [] })
    const whole = this.wholeRange(s, e)
    if (whole) return { blocks: [...this.st.blocks.slice(whole[0], whole[1] + 1).filter((b) => b.t !== 'sect'), end()], closed: true, cut: false }
    const r = this.cellRange(sel)
    if (r && r.cells > 1) return { blocks: [withoutHidden(tableOfCells(r.t, r.rect)), end()], closed: true, cells: true, cut: false }
    const a = path(s.pa)
    const b = path(e.pa)
    let blocks: Block[]
    let closed = false
    /** whether the first and the last block are the paragraphs the selection starts and ends in (else whole rows) */
    let head = true
    if (a.slice(0, -1).join('.') === b.slice(0, -1).join('.')) {
      const c = this.container(s.pa)
      if (!c) return undefined
      blocks = c.list.slice(a[a.length - 1], b[b.length - 1] + 1).filter((x) => x.t !== 'sect')
    } else if (a[0] < b[0]) {
      // (into or out of a table: the rows the selection has a part of, whole)
      const rows = (bi: number, from?: number, to?: number): Block => {
        const t = this.tableAt(bi)!
        const rect = rectOf(t, [from ?? 0, 0], [to ?? t.rows.length - 1, t.rows[to ?? t.rows.length - 1].cells.length - 1])
        return rect ? withoutHidden(tableOfCells(t, rect)) : t
      }
      head = a.length === 1
      closed = b.length > 1
      blocks = [
        head ? this.st.blocks[a[0]] : rows(a[0], a[1]),
        ...this.st.blocks.slice(a[0] + 1, b[0]).filter((x) => x.t !== 'sect'),
        ...(closed ? [rows(b[0], undefined, b[1]), end()] : [this.st.blocks[b[0]]]),
      ]
    } else return undefined
    // (the runs the offsets count: those of a text box are none of its paragraph's)
    const runsIn = (bs: Block[]): Inline[] => bs.flatMap((x) => (x.t === 'p' ? x.runs : x.t === 'tbl' ? x.rows.flatMap((row) => row.cells.flatMap((c) => runsIn(c.blocks))) : []))
    const flat = runsIn(blocks)
    const first = blocks[0]
    const last = blocks[blocks.length - 1]
    if (last?.t !== 'p' || (head && first.t !== 'p')) return undefined
    const from = head ? s.o : 0
    const to = closed ? plen(flat as RRun[]) : plen(flat as RRun[]) - plen(last.runs as RRun[]) + e.o
    // (of a field the selection has a part of, the text is taken and not the marks: see `staying`)
    const part = new Set<Inline>(staying(flat as RRun[], from, to) as Inline[])
    const sliced = blocks.map((x, i): Block => {
      if (x.t !== 'p') return x
      const lo = head && i === 0 ? s.o : 0
      const hi = !closed && i === blocks.length - 1 ? e.o : plen(x.runs as RRun[])
      return { ...x, runs: sliceRunsOf(x, lo, hi).filter((y) => !part.has(y)) }
    })
    unfield(sliced)
    return { blocks: sliced, closed, whole: blocks.length === 1 && !s.o && e.o === plen((first as Paragraph).runs as RRun[]), cut: false }
  }

  private write(clip: Clip, data: DataTransfer) {
    const room = { ...MAX_COPIED }
    const shown = new Map([...(this.input.root?.querySelectorAll<HTMLImageElement>('img[data-oe-own]') ?? [])].map((x) => [x.dataset.oeOwn!, x]))
    // (a picture for other programs, and the name of the paragraph's style for other documents)
    const dressed = (blocks: Block[]): Block[] =>
      blocks.map((b): Block => {
        if (b.t === 'tbl') return { ...b, rows: b.rows.map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, blocks: dressed(c.blocks) })) })) }
        if (b.t !== 'p') return b
        const styleName = b.sid ? this.styles.find((x) => x.id === b.sid)?.name : undefined
        const heading = b.ps.outline !== undefined || /^(heading|title)/i.test(styleName ?? '')
        const runs = b.runs.map((r): Inline => {
          // (the size and font the document gives all text are no look of this one's, and a heading has its own)
          if (r.t === 'text') return { ...r, s: { ...r.s, ...(heading || r.s.sz === (this.defaultSz ?? 11) ? { sz: undefined } : {}), ...(heading || r.s.font === this.defaultFont ? { font: undefined } : {}) } }
          if (r.t !== 'img' || r.away !== undefined) return r
          const own = pictureKey(this.client, r)
          // (another document takes the picture and not its frame: the turn goes in the pixels, the size is what it takes)
          const framed = !!(r.look?.rot || r.look?.flipH || r.look?.flipV) && !r.group
          const data = pictureAddress(shown.get(own), own, room, framed ? r : undefined)
          return { ...r, own, data, ...(framed && data ? turnedSize(r.w, r.h, r.look!.rot) : {}) } as Inline
        })
        return { ...b, runs, copied: { style: styleName } } as Paragraph & Copied
      })
    const blocks = clip.closed ? clip.blocks.slice(0, -1) : clip.blocks
    const html = docxBodyHtml(dressed(this.withTitles(blocks)), undefined, 'clipboard', true)
    // (text out of a paragraph is pasted as text, not as the item or the heading it is of)
    const part = clip.blocks.length === 1 && !clip.whole
    const text = docxToText(blocks).replace(/\n$/, '')
    data.setData('text/html', this.clips.keep(clip, part ? html.replace(/<(h[1-6]|li)\b/, '<$1 data-oe-part') : html, text))
    data.setData('text/plain', text)
  }

  /** what is taken out by `remove` is being cut: see `trackEdit` */
  private cutting = false

  /** what a cut takes out: cells are emptied, paragraphs selected whole go, marks and all */
  remove(sel: Sel) {
    this.cutting = true
    try {
      this.takeOut(sel)
    } finally {
      this.cutting = false
    }
  }

  private takeOut(sel: Sel) {
    const [s, e] = ordered(this, sel)
    const r = this.cellRange(sel)
    if (r && r.cells > 1 && !this.wholeRange(s, e)) return this.emptyCells(r)
    // (the paragraph the selection ends before stays as it is, not joined to the first: that would give it its look.
    // Where changes are tracked the paragraphs stay, marked)
    const pas = s.pa !== e.pa && !s.o && !e.o && !s.pa.includes('.') && !this.tracking ? this.span(s.pa, e.pa) : null
    const bi = Number(s.pa)
    const pids = pas?.map((pa) => this.para(pa)!.pid)
    // (not the parts of a paragraph a page break cuts: it is written whole)
    if (pas && new Set(pids).size === pids!.length && (this.st.blocks[bi - 1] as Paragraph | undefined)?.pid !== pids![0]) {
      this.replaceBlocks(bi, pas.length, [this.para(e.pa)!], { a: s, f: s })
      return
    }
    opDelete(this, sel)
  }

  /**
   * Whether `remove` can take `sel` out: not a range that ends in the middle of a table and starts outside it, nor cells
   * one of which holds what is not emptied (see `emptyCells`)
   */
  removable(sel: Sel): boolean {
    const [s, e] = ordered(this, sel)
    const r = this.cellRange(sel)
    if (r && r.cells > 1 && !this.wholeRange(s, e)) return cellsIn(r.t, r.rect).every((c) => c.cell.blocks.every((b) => b.t === 'p' && b.pid !== undefined && !b.ro))
    return s.pa === e.pa || !!this.span(s.pa, e.pa) || (!s.pa.includes('.') && !e.pa.includes('.'))
  }

  within(sel: Sel, pa: string): boolean | undefined {
    const r = this.cellRange(sel)
    if (!r || r.cells < 2 || this.wholeRange(...ordered(this, sel))) return undefined
    const [bi, ri, ci] = pa.split('.').map(Number)
    return bi === r.bi && cellsIn(r.t, r.rect).some((c) => c.ri === ri && c.ci === ci)
  }

  find(p: Paragraph): string | undefined {
    const all = this.allParas()
    const found = all.find((x) => x.p === p)
    if (found) return found.pa
    const same = all.filter((x) => x.p.pid === p.pid)
    return same.length === 1 ? same[0].pa : undefined
  }

  /**
   * Takes the text out of cells that were cut. Not where one holds what a paste would not bring back into cells (a table
   * in the cell, text that is read only): they are copied, nothing goes.
   */
  private emptyCells(r: NonNullable<ReturnType<DocxEditor['cellRange']>>) {
    const cells = new Set(cellsIn(r.t, r.rect).map((c) => c.cell))
    const all = [...cells].flatMap((c) => c.blocks)
    if (all.every(blankPara) || !all.every((b) => b.t === 'p' && b.pid !== undefined && !b.ro)) return
    const mark = this.tracking ? this.mark() : undefined
    const { r0, g0 } = r.rect
    this.putTable(r.bi, r.t, patchCells(r.t, r.rect, (c) => (!cells.has(c) || c.blocks.every(blankPara) ? c : { ...c, blocks: this.refilled(c, [], mark) })), r0, g0)
  }

  /** what `cell` holds with the text of `blocks` in place of its own; with a `mark` that stays, as deleted */
  private refilled(cell: TableCell, blocks: Block[], mark: TrackMark | undefined): Block[] {
    const paras = blocks.map((b) => ({ ...this.cellPara(cell), runs: (b as Paragraph).runs }))
    const next = paras.length ? paras : [this.cellPara(cell)]
    const was = cell.blocks.filter((b): b is Paragraph => b.t === 'p')
    if (!mark || !was.length) return next
    // (all of what the cell held is replaced, whatever the two have in common)
    const all: Sel = { a: { pa: '0', o: 0 }, f: { pa: String(was.length - 1), o: plen(was[was.length - 1].runs as RRun[]) } }
    return trackEdit(was, next, '0', all, all, mark, [0, 0], !this.client.info?.imported, this.cutting).next
  }

  /** a selection dragged out of the editor takes what a copy of it would */
  drag(sel: Sel, data: DataTransfer) {
    const clip = collapsed(sel) ? undefined : this.clipOf(sel)
    if (clip) this.write(clip, data)
  }

  /** what a drag within the editor moves (`copy`: copies) goes into `data`, for `pasteRich`; false: it cannot be moved */
  carry(sel: Sel, data: DataTransfer, copy: boolean): boolean {
    if (!copy && !this.removable(sel)) return false
    const clip = this.clipOf(sel)
    if (!clip) return false
    clip.cut = clip.moved = !copy
    this.write(clip, data)
    return true
  }

  tracks() {
    return this.tracking
  }

  // ---------------------------------------------------------------- blocks (tables)

  /**
   * The width (pt) of the text where block `bi` is, for sizing new tables and pictures there. Asked at the moment of
   * use: sections differ, and the caret moves without the view rendering.
   */
  widthAt: (bi: number) => number = () => 468
  /** and the height of its pages' text, which no picture put in is taller than; set by the view */
  heightAt: (bi: number) => number = () => 648
  /** told of pictures that could not be put in, by their formats; set by the view */
  refusedPictures: (formats: string[]) => void = () => {}

  /** the width (pt) for what stands in the paragraph at `pa`: the text's, in a cell what the cell gives (see `cellRoom`) */
  private roomAt(pa: string): number {
    const [bi, ri, ci] = path(pa)
    const width = this.widthAt(bi)
    const t = this.st.blocks[bi]
    if (ri === undefined || ci === undefined || t?.t !== 'tbl') return width
    const at = gridOf(t).cells.find((c) => c.ri === ri && c.ci === ci)
    return at ? cellRoom(columnWidths(t, width), at.g, at.cell.colSpan, at.cell.pad) : width
  }
  /** document default font (CSS) / size, shown when a run inherits them */
  defaultFont?: string
  defaultSz?: number

  private prevParaPid(bi: number): number | undefined {
    for (let i = bi - 1; i >= 0; i--) {
      const b = this.st.blocks[i]
      if (b.t === 'p' && b.pid !== undefined) return b.pid
    }
    return undefined
  }

  /**
   * Where the worker puts the `count` blocks at `bi` it has not got (see `BlockPlace`): a table new to the file, one of
   * the file brought back (the paragraphs around its old place may have been joined and split since, or be new),
   * paragraphs between two tables. Never after the paragraph before a table they follow: the file would have them before
   * that table (two tables pasted together were saved the other way round; one pasted after a table of the file, before it).
   */
  private placeAt(bi: number, count = 1): BlockPlace {
    const { blocks } = this.st
    // (a section break is part of the paragraph before it, and so are several, of paragraphs that are gone)
    let prev = bi - 1
    let next = bi + count
    while (blocks[prev]?.t === 'sect') prev--
    while (blocks[next]?.t === 'sect') next++
    const id = (b: Block | undefined) => (b?.t === 'p' ? b.pid : b?.t === 'tbl' ? (b.item !== undefined ? fileTable(b.item) : b.tid) : undefined)
    return { anchor: id(blocks[prev]), before: id(blocks[next]), near: this.prevParaPid(bi) }
  }

  /** writes the table at `bi` whole; `want`: paragraphs of it whose style or list changed (as sendParas) */
  private commitTable(bi: number, want: number[] = [], now = false) {
    const t = this.st.blocks[bi] as Table
    if (t?.t !== 'tbl' || t.tid === undefined) return
    if (this.batch && !now) {
      const set = this.batch.tables.get(t.tid) ?? new Set<number>()
      this.batch.tables.set(t.tid, set)
      for (const pid of want) set.add(pid)
      return
    }
    const spec = tableSpec(t)
    const pids = spec.rows.flatMap((r) => r.cells.flatMap((c) => c.paras.map((p) => p.pid)))
    const convert = pids.filter((pid) => want.includes(pid) || this.stale.has(pid))
    this.send('docx.table', { tid: t.tid, item: t.item, ...this.placeAt(bi), spec, want: convert }, pids, convert)
  }

  /** what the next change of top-level blocks moves from one paragraph to another (told by who makes it, see `Moved`) */
  private moving?: Moved

  /** … the text of `from` cut at `at`, and what is made of it: paragraphs and their text */
  private movesText(from: Paragraph[], to: [pid: number, text: string][], at: number) {
    const cut = textDiff(linesOf(from), to.map(([, text]) => text).join('\n'))
    this.moving = { from: [...new Set(from.map((p) => p.pid!))], to: to.map(([pid]) => pid), slack: (cut?.at ?? at) - at }
  }

  /**
   * About to undo (`side` before) or redo an entry of blocks. What the cells of its tables hold is not of the entry: the
   * paragraphs in them stay as they are now, edited since maybe. The other side of the entry has the tables as they are
   * now, to go back to. False: a cell that would go (of a row added, say) holds what someone else wrote there since, and
   * the step is left out.
   */
  private readyBlocks(e: Entry, side: 'before' | 'after'): boolean {
    const other = side === 'before' ? 'after' : 'before'
    const { [side]: list, [other]: from } = e.blocks!
    this.moving = e.moved && (side === 'after' ? e.moved : { ...e.moved, from: e.moved.to, to: e.moved.from })
    const same = (b: Block) => (x: Block): x is Table => x.t === 'tbl' && sameBlock(x, b)
    const now = from.map((b) => (b.t === 'tbl' && this.st.blocks.find(same(b))) || b)
    const put = list.map((b) => {
      const [was, cur] = [from.find(same(b)), now.find(same(b))]
      return b.t === 'tbl' && was && cur ? keepCells(b, cur, new Set([...pidsIn(b), ...pidsIn(was)]), undefined, mergedInto(was, b)) : b
    })
    if (this.remoteLast > (e.made ?? 0)) {
      const [stays, had, last] = [new Set(put.flatMap(pidsIn)), heldIn(from), e.at ?? e.made ?? 0]
      for (const [pid, { text, objects }] of heldIn(now)) {
        const was = had.get(pid)
        if (!stays.has(pid) && (was?.text !== text || (was.objects !== objects && (this.remoteAt.get(pid) ?? 0) > last))) return false
      }
    }
    e.blocks = { bi: e.blocks!.bi, before: put, after: put, [other]: now }
    return true
  }

  /** Replaces top-level blocks (table insert/delete/restructure) with history + write-back. */
  /** `want`: the paragraphs brought in are converted again (what a collaborator's op brings is shown as this copy has it) */
  replaceBlocks(bi: number, count: number, next: Block[], sel: Sel | null, history = true, want = false) {
    // (undo of a deletion near the end, where a collaborator took blocks away since: at the end)
    bi = Math.min(bi, this.st.blocks.length)
    const before = this.st.blocks.slice(bi, bi + count)
    const ends = this.endsAt(bi - 1, bi + count)
    // (cells that moved look as their new places do: after a command, an undo, a collaborator's change alike)
    next = next.map((b) => (b.t === 'tbl' ? dressTable(b) : b))
    this.st.blocks.splice(bi, count, ...next)
    next.forEach((b, i) => this.estimate(before[i] ?? before[0], b))
    // (the space around those beside them may be another now)
    for (const k of [bi - 1, bi + next.length]) if (this.st.blocks[k]) this.st.dirty.add(this.st.blocks[k])
    if (bi < this.st.frontier) this.st.frontier = Math.max(0, this.st.frontier + next.length - count)
    if (sel) sel = { a: this.seen(sel.a), f: this.seen(sel.f) }
    // (as `replace`: a paste that brought a table into a paragraph a page break cuts left the break's part after the
    // paste's last line with the id of the first, the paragraph in two pieces, and the break out of the file)
    const moved = this.followParts(this.st.blocks, bi + next.length, before[before.length - 1], next[next.length - 1])
    // what the change wrote: its blocks, and those parts (the history keeps its blocks alone: undone, the parts follow back)
    const was = moved.length ? [...before, ...moved.map((m) => m[0])] : before
    const now = moved.length ? [...next, ...moved.map((m) => m[1])] : next
    const key = (b: Block) => (b.t === 'tbl' ? `t${b.tid ?? 'i' + b.item}` : b.t === 'p' ? `p${b.pid}` : '')
    const nextKeys = new Set(now.map(key))
    const beforeKeys = new Set(was.map(key))
    // paragraphs that appear / disappear
    const anchorP = [...was, ...now].find((b): b is Paragraph => b.t === 'p' && b.pid !== undefined && beforeKeys.has(key(b)) && nextKeys.has(key(b)))
    const added = now.filter((b): b is Paragraph => b.t === 'p' && b.pid !== undefined && !beforeKeys.has(key(b)))
    const removed = was.filter((b): b is Paragraph => b.t === 'p' && b.pid !== undefined && !nextKeys.has(key(b)))
    // (paragraphs new here are converted, as an edit's are: see `commit`)
    const convert = want || added.length > 0
    const hadPids = new Set(was.flatMap((b) => (b.t === 'p' ? (b.pid !== undefined ? [b.pid] : []) : pidsIn(b))))
    // paragraphs kept but replaced by another version (undo, collaborators) must reach the worker too
    const beforeObj = new Map(was.map((b) => [key(b), b]))
    const changed = now.some((b) => b.t === 'p' && b.pid !== undefined && beforeObj.has(key(b)) && beforeObj.get(key(b)) !== b)
    const whole = !!anchorP && (added.length > 0 || removed.length > 0 || changed)
    this.writeEnds(ends, bi - 1, whole ? bi : bi + next.length)
    if (anchorP && whole) {
      // (a paragraph a page break cuts is written whole: all its parts, as they stand now)
      const pids = [...new Set(now.flatMap((b) => (b.t === 'p' && b.pid !== undefined ? [b.pid] : [])))]
      const at = new Map(now.map((b, i) => [b.t === 'p' ? b.pid : undefined, bi + i]))
      const specs = pids.map((pid) => this.specOf(this.st.blocks, this.partsOf(this.st.blocks, pid, at.get(pid)!), at.get(pid)))
      this.sendParas(anchorP.pid!, specs, removed.map((p) => p.pid!), convert)
    } else if (!anchorP && (added.length || removed.length)) {
      // no paragraph of the range stays (a table and the empty paragraph after it, taken away or brought back by a
      // collaborator's edit or the undo of it): those going are taken out on their own, those coming are written after
      // the paragraph right before the range, else before the one right after it, else next to the table there (see
      // `placeAt`). The tables of the range that are new to the file are written next, each next to a block that has its place.
      // (a paragraph a page break cuts is several blocks of one pid: one paragraph to the worker, all its parts in one)
      const gone = [...new Set(removed.map((p) => p.pid!))]
      if (gone.length) this.sendParas(gone[0], [], gone.slice(1))
      if (added.length) {
        const at = (i: number) => {
          const b = this.st.blocks[i]
          return b?.t === 'p' && b.pid !== undefined ? this.partsOf(this.st.blocks, b.pid, i) : null
        }
        const specs = [...new Set(added.map((p) => p.pid!))].map((pid) => this.specOf(this.st.blocks, added.filter((p) => p.pid === pid), bi))
        const prev = at(bi - 1)
        const after = prev ? null : at(bi + now.length)
        if (prev) this.sendParas(prev[0].pid!, [this.specOf(this.st.blocks, prev), ...specs], [], convert)
        else if (after) this.sendParas(after[0].pid!, [...specs, this.specOf(this.st.blocks, after)], [], convert)
        else this.sendParas(specs[0].from, specs, [], convert, this.placeAt(bi, now.length))
      }
    }
    for (const b of before) if (b.t === 'tbl' && !nextKeys.has(key(b)) && (b.tid !== undefined || b.item !== undefined)) this.send('docx.table', { tid: b.tid ?? -1, item: b.item, spec: null }, [], [])
    next.forEach((b, i) => {
      if (b.t !== 'tbl') return
      // an original table coming back (undo of its deletion) is regenerated from the model like a new one
      if (b.tid === undefined && !beforeKeys.has(key(b))) this.st.blocks[bi + i] = { ...b, tid: this.nextPid++ }
      // (the paragraphs new here, in a table new or not, are converted, see `commit`)
      const cells = pidsIn(this.st.blocks[bi + i])
      this.commitTable(bi + i, want || !beforeKeys.has(key(b)) ? cells : cells.filter((pid) => !hadPids.has(pid)))
    })
    const moving = this.moving
    this.moving = undefined
    this.onCommit?.({ kind: 'blocks', bi, before: was, next: now, moved: moving })
    if (!history) this.catchUp()
    if (history) {
      const s = sel ?? this.input.lastSel ?? { a: { pa: String(bi), o: 0 }, f: { pa: String(bi), o: 0 } }
      this.history.push({ pas: [], before: [], after: [], blocks: { bi, before, after: next }, selBefore: this.input.lastSel ?? s, selAfter: s, label: 'table', t: Date.now(), made: ++this.tick })
      this.future = []
      this.forget()
      this.history[this.history.length - 1].moved = moving
    }
    if (sel) this.pendingSel = sel
    this.onDirty?.()
    this.changed()
  }

  private emptyPara(tpl: Paragraph): Paragraph {
    return {
      t: 'p', ps: { ...tpl.ps, indFirst: undefined, indL: undefined }, runs: [], markSz: tpl.markSz, markFont: tpl.markFont,
      pid: this.nextPid++, from: tpl.from ?? tpl.pid, orig: [], edited: true, pd: { style: '', list: 'none', pageBreak: false }, sid: undefined,
    }
  }

  insertTable(rowsN: number, colsN: number) {
    const sel = this.input.sel()
    let bi = sel ? Number(sel.f.pa.split('.')[0]) : -1
    // (after the paragraph, all of it: a page break cuts some into parts, which the file writes as one paragraph)
    while (bi >= 0 && this.st.blocks[bi]?.t === 'p' && (this.st.blocks[bi + 1] as Paragraph | undefined)?.t === 'p' && (this.st.blocks[bi + 1] as Paragraph).pid === (this.st.blocks[bi] as Paragraph).pid) bi++
    const p = this.st.blocks[bi]
    if (!sel || sel.f.pa.includes('.') || p?.t !== 'p' || p.pid === undefined) return
    const t: Table = { ...newTable(rowsN, colsN, this.widthAt(bi), () => this.emptyPara(p)), tid: this.nextPid++ }
    // (an empty paragraph gives the table its place and goes below it, as in Word. Not after another table: the two
    // would be one)
    const prev = this.st.blocks[bi - 1]
    const instead = prev?.t !== 'tbl' && this.isEmptyPara(bi)
    const after: Block[] = instead ? [t, p] : [p, t]
    const nextBlock = this.st.blocks[bi + 1]
    if (!instead && (!nextBlock || nextBlock.t !== 'p')) after.push(this.emptyPara(p))
    const at = { pa: `${instead ? bi : bi + 1}.0.0.0`, o: 0 }
    this.replaceBlocks(bi, 1, after, { a: at, f: at })
  }

  /** an empty paragraph for a cell like `tpl` */
  private cellPara(tpl: { blocks: Block[] }): Paragraph {
    const p = tpl.blocks.find((b): b is Paragraph => b.t === 'p') ?? (this.st.blocks.find((b) => b.t === 'p' && b.pid !== undefined) as Paragraph)
    // (what the template cell's paragraph changes of the one it was made from comes along: a cell of a table made in a
    // heading has the heading's paragraph properties, and its own style taken off; without it, the new cell was a heading;
    // not a page break before it)
    return { ...this.emptyPara(p), pd: { ...p.pd, pageBreak: false }, ps: p.ps, sid: p.sid }
  }

  /** the table at `bi` as a change of it starts from: with a grid, where the file's holds only placeholders */
  private tableAt(bi: number): Table | undefined {
    const t = this.st.blocks[bi]
    if (t?.t !== 'tbl') return undefined
    return t.fit ? { ...t, cols: columnWidths(t, this.widthAt(bi)), fit: undefined } : t
  }

  /** Structural table edit at the caret's cell. */
  tableOp(kind: 'rowAbove' | 'rowBelow' | 'colLeft' | 'colRight' | 'delRow' | 'delCol' | 'delTable') {
    const sel = this.input.sel()
    if (!sel || path(sel.f.pa).length !== 4) return
    const [bi, ri, ci] = sel.f.pa.split('.').map(Number)
    const t = this.tableAt(bi)
    if (!t) return
    const at = gridOf(t).cells.find((c) => c.ri === ri && c.ci === ci)
    const g = at?.g ?? 0
    const mk = (tpl: { blocks: Block[] }) => this.cellPara(tpl)
    let next: Table | null = t
    let caret = `${bi}.${ri}.${ci}.0`
    switch (kind) {
      case 'rowAbove':
        next = insertRow(t, ri, false, mk)
        caret = `${bi}.${ri}.0.0`
        break
      case 'rowBelow':
        next = insertRow(t, ri, true, mk)
        caret = `${bi}.${newRowAt(t, ri, true)}.0.0`
        break
      case 'colLeft':
      case 'colRight': {
        // (the sides are those seen: of a right-to-left table the column at the left is the one after)
        const after = (kind === 'colRight') !== !!t.bidi
        // (after a merged cell: after the last column it covers)
        next = insertCol(t, after ? g + Math.max(1, at?.cell.colSpan ?? 1) - 1 : g, after, mk)
        if (after) caret = `${bi}.${ri}.${ci + 1}.0`
        break
      }
      case 'delRow':
        next = deleteRow(t, ri, mk)
        if (next) caret = `${bi}.${Math.min(ri, next.rows.length - 1)}.0.0`
        break
      case 'delCol': {
        next = deleteCol(t, g)
        // the cell before it in the row, else the one after; none: the row went with its last cell, a merged cell that
        // covered it. Found by what it holds: rows that went moved it up
        const row = t.rows[ri]?.cells ?? []
        const { at } = gridOf(t)
        const to = row[ci - 1] ?? (row[ci]?.colSpan > 1 ? row[ci] : (row[ci + 1] ?? at(ri, g - 1)?.cell ?? at(ri, g + 1)?.cell))
        const now = next && gridOf(next).cells.find((c) => c.cell.blocks === to?.blocks)
        caret = `${bi}.${now?.ri ?? 0}.${now?.ci ?? 0}.0`
        break
      }
      case 'delTable':
        next = null
        break
    }
    if (!next) {
      const to = this.beside(bi)
      const at = to && { pa: path(to.pa)[0] > bi ? shiftPaBlock(to.pa, -1) : to.pa, o: to.o }
      this.replaceBlocks(bi, 1, [], at ? { a: at, f: at } : null)
      return
    }
    next = { ...next, tid: t.tid ?? this.nextPid++ }
    // (a cell may start with a table: in its first paragraph)
    const [, r, c] = caret.split('.').map(Number)
    const first = next.rows[r]?.cells[c]?.blocks.findIndex((b) => b.t === 'p') ?? 0
    if (first > 0) caret = `${bi}.${r}.${c}.${first}`
    this.replaceBlocks(bi, 1, [next], { a: { pa: caret, o: 0 }, f: { pa: caret, o: 0 } })
  }

  /** The cells the selection covers (a caret in a cell: that cell), grown to whole merged cells. `cells`: how many are shown. */
  cellRange(sel: Sel | null = this.input.sel()): { bi: number; t: Table; rect: CellRect; cells: number } | null {
    if (!sel) return null
    const a = path(sel.a.pa)
    const f = path(sel.f.pa)
    if (a.length !== 4 || f.length !== 4 || a[0] !== f[0]) return null
    const t = this.tableAt(a[0])
    if (!t) return null
    const rect = rectOf(t, [a[1], a[2]], [f[1], f[2]])
    return rect ? { bi: a[0], t, rect, cells: cellsIn(t, rect).length } : null
  }

  /** replaces the table of a cell range, caret in the range's top-left cell */
  private putTable(bi: number, t: Table, next: Table, r0: number, g0: number) {
    const gc = gridOf(next).at(r0, g0)
    const caret = `${bi}.${gc?.ri ?? r0}.${gc?.ci ?? 0}.0`
    this.replaceBlocks(bi, 1, [{ ...next, tid: t.tid ?? this.nextPid++ }], { a: { pa: caret, o: 0 }, f: { pa: caret, o: 0 } })
  }

  /** Merges the selected cells, or splits the merged cell at the caret. */
  mergeCells(): boolean {
    const r = this.cellRange()
    if (!r) return false
    const next = mergeCells(r.t, r.rect)
    if (!next) return false
    this.putTable(r.bi, r.t, next, r.rect.r0, r.rect.g0)
    return true
  }

  unmergeCell(): boolean {
    const sel = this.input.sel()
    if (!sel || !sel.f.pa.includes('.')) return false
    const [bi, ri, ci] = path(sel.f.pa)
    const t = this.tableAt(bi)
    if (!t) return false
    const g = gridOf(t).cells.find((c) => c.ri === ri && c.ci === ci)?.g ?? 0
    const next = unmergeCell(t, ri, ci, (tpl) => this.cellPara(tpl))
    if (!next) return false
    this.putTable(bi, t, next, ri, g)
    return true
  }

  /** Borders of the selected cells; `css` is the line drawn ('0.5pt solid #000000'). */
  setCellBorders(preset: BorderPreset, css = '0.5pt solid #000000') {
    const r = this.cellRange()
    // (left and right are the sides seen: a right-to-left table says them the other way round)
    const side = r?.t.bidi && preset === 'left' ? 'right' : r?.t.bidi && preset === 'right' ? 'left' : preset
    if (r) this.putTable(r.bi, r.t, setBorders(r.t, r.rect, side, css), r.rect.r0, r.rect.g0)
  }

  /** Fill of the selected cells (null: no fill). */
  setCellShade(color: string | null) {
    const r = this.cellRange()
    if (r) this.putTable(r.bi, r.t, patchCells(r.t, r.rect, (c) => ({ ...c, shd: color ?? undefined, set: { ...c.set, shd: true } })), r.rect.r0, r.rect.g0)
  }

  setCellVAlign(v: 'top' | 'middle' | 'bottom') {
    const r = this.cellRange()
    if (r) this.putTable(r.bi, r.t, patchCells(r.t, r.rect, (c) => ({ ...c, vAlign: v === 'top' ? undefined : v, set: { ...c.set, vAlign: true } })), r.rect.r0, r.rect.g0)
  }

  /** Makes the selected columns (one cell selected: every column) the same width. */
  distributeColumns() {
    const r = this.cellRange()
    if (r) this.putTable(r.bi, r.t, distributeCols(r.t, r.cells > 1 ? r.rect : undefined), r.rect.r0, r.rect.g0)
  }

  /** Copy only the path from the outer table to the edited cell. */
  private withCellBlocks(t: Table, addr: number[], i: number, next: Block[]): Table {
    const ri = addr[i + 1], ci = addr[i + 2], at = addr[i + 3]
    const rows = t.rows.slice()
    const cells = rows[ri].cells.slice()
    const cell = cells[ci]
    let blocks = next
    if (i + 4 < addr.length) {
      blocks = cell.blocks.slice()
      blocks[at] = this.withCellBlocks(blocks[at] as Table, addr, i + 3, next)
    }
    cells[ci] = { ...cell, blocks }
    rows[ri] = { ...rows[ri], cells }
    return { ...t, rows, nestedChanged: true }
  }

  resizeTable(pa: string, cols: number[], heights?: number[]) {
    const c = this.container(pa)
    const t = c?.list[c.at]
    if (!c || t?.t !== 'tbl' || cols.length !== t.cols.length || cols.some(w => !Number.isFinite(w) || w <= 0)) return
    const rows = heights ? t.rows.map((row, i) => heights[i] > 0
      ? { ...row, h: +heights[i].toFixed(2), exact: false, resized: true } : row) : t.rows
    const resized: Table = { ...t, fit: undefined, cols: cols.map(w => +w.toFixed(2)), rows, nestedChanged: true }
    const addr = path(pa)
    const bi = addr[0]
    const root = this.st.blocks[bi] as Table
    let result = resized
    if (c.cell) {
      const blocks = c.list.slice()
      blocks[c.at] = resized
      result = this.withCellBlocks(root, addr, 0, blocks)
    }
    this.replaceBlocks(bi, 1, [{ ...result, tid: root.tid ?? this.nextPid++ }], this.input.lastSel)
  }

  // ---------------------------------------------------------------- inserts

  /**
   * `file` as a picture of the document (see `officePicture`): the part a run shows, and its size on paper in px.
   * Undefined for one that cannot be put in: its format is noted in `refused`.
   */
  private async addPicture(file: Blob, refused: string[]) {
    try {
      const { bytes, ext, svg, size } = await officePicture(file, this.client.info)
      return { ...(await this.client.call('docx.image', bytes, ext, svg)), dims: size ?? (await imageSize(file)) }
    } catch (e) {
      console.warn('[office-engine] picture not inserted', e)
      refused.push(e instanceof PictureError ? e.format : (file.type.split('/')[1] || 'unknown').toUpperCase())
      return undefined
    }
  }

  /** `w` × `h` px as points, scaled down to fit the text area where `pa` stands: `room` wide, its page's text high */
  private fitted({ w, h }: { w: number; h: number }, pa: string, room = this.roomAt(pa)) {
    const scale = Math.min(1, room / Math.max(1, w * 0.75), this.heightAt(path(pa)[0]) / Math.max(1, h * 0.75))
    return { w: +(w * 0.75 * scale).toFixed(1), h: +(h * 0.75 * scale).toFixed(1) }
  }

  bodyText(): string {
    const lines: string[] = []
    eachParagraph(this.st.blocks, (p, spot) => {
      if (!spot.hidden) lines.push(p.runs.map(x => x.t === 'text' && x.tc?.k !== 'del' ? x.text : '').join(''))
    }, x => x.t === 'box' && (!!x.hidden || x.tc?.k === 'del'))
    return lines.join('\n')
  }

  replaceLiteral(key: string, value: string): number {
    // The object marker represents pictures, fields and other non-text runs.
    if (!key || key.includes('\uFFFC') || key === value) return 0
    const matches: { pa: string; a: number; b: number }[] = []
    eachParagraph(this.st.blocks, (p, { pa, hidden }) => {
      if (hidden || !pa || p.ro || p.pid === undefined) return
      for (const [a, b] of findLive(p.runs, key, Infinity, literalMatches)) matches.push({ pa, a, b })
    }, () => true)
    if (matches.length) this.replaceAll(matches, value)
    return matches.length
  }

  private hostSelection(): Sel {
    const sel = this.pendingSel ?? this.input.sel()
    if (sel && this.para(sel.a.pa) && this.para(sel.f.pa)) return sel
    const end = this.all()?.f
    if (!end) throw new Error('No editable Word paragraph')
    return { a: end, f: end }
  }

  insertHostText(text: string) {
    if (text) opInsert(this, this.hostSelection(), text, { apart: true })
  }

  private imageIds = new WeakMap<Inline, number>()

  private visitImages(see: (x: Extract<Inline, { t: 'img' }>, id: string, pa: string, o: number) => void) {
    eachParagraph(this.st.blocks, (p, { pa, hidden }) => {
      if (hidden || !pa || p.pid === undefined || p.ro) return
      let o = 0
      for (const x of p.runs) {
        if (x.t === 'img' && !x.hidden && x.away === undefined && x.tc?.k !== 'del') {
          let id = this.imageIds.get(x)
          if (!id) this.imageIds.set(x, id = ++imageSerial)
          see(x, `${id}:${pa}:${o}`, pa, o)
        }
        o += x.t === 'text' ? x.text.length : 1
      }
    }, () => true)
  }

  bodyImages(): WordImage[] {
    const selected = this.imageSel()?.a
    const out: WordImage[] = []
    this.visitImages((x, id, pa, o) => {
      out.push({ id, width: x.w, height: x.h, selected: selected?.pa === pa && selected.o === o })
    })
    return out
  }

  async hostImage(file: Blob, active: () => boolean, id?: string) {
    const sel = this.hostSelection()
    const before = this.writes
    const added = await this.addPicture(file, [])
    if (!added) throw new Error('Could not read image')
    if (!active() || this.client.closed || this.writes !== before) throw new Error('Document changed while reading image')
    const { path: target, rid } = added
    if (id === undefined) {
      const dims = this.fitted(added.dims, ordered(this, sel)[0].pa)
      opInsertRuns(this, sel, [[{ t: 'img', target, rid, ...dims } as RRun]], { label: 'image' })
      if (this.writes === before) throw new Error('Image was not inserted')
      return
    }
    let at: Pos | undefined
    this.visitImages((x, key, pa, o) => {
      if (key === id && !this.refused(x, 'replace')) at = { pa, o }
    })
    if (!at) throw new Error('Image not found or not replaceable')
    const range = { a: at, f: { pa: at.pa, o: at.o + 1 } }
    const replaced = this.patchObjects(range, x => x.t === 'img' ? { ...x, target, rid, crop: undefined, repl: !!x.src } : x)
    if (!replaced) throw new Error('Image was not replaced')
  }

  async insertImages(files: Blob[], at?: Sel) {
    const sel = at ?? this.input.sel()
    if (!sel) return
    const runs: Inline[] = []
    const refused: string[] = []
    for (const f of files) {
      const added = await this.addPicture(f, refused)
      if (added) runs.push({ t: 'img', target: added.path, ...this.fitted(added.dims, ordered(this, sel)[0].pa), rid: added.rid })
    }
    if (refused.length) this.refusedPictures(refused)
    if (runs.length) opInsertRuns(this, sel, [runs as RRun[]], { label: 'image' })
  }

  // ---------------------------------------------------------------- as you type

  /** the text of `p` up to `o`, with a sign for each character that is not plain text of its author (see autoformat.ts) */
  private plainText(p: Paragraph, o: number): string {
    return sliceRuns(p.runs as RRun[], 0, o).map((r) => {
      if (r.t !== 'text') return OBJECT.repeat(rlen(r))
      const is = r as Inline & { t: 'text' }
      return is.tc?.k === 'del' ? GONE.repeat(is.text.length) : linkOf(r) !== undefined || CODE_FONT.test(is.s?.font ?? '') ? TAKEN.repeat(is.text.length) : is.text
    }).join('')
  }

  onTyped(at: Pos, text: string, entered = false) {
    const { links, typography, lang } = this.autoFormat
    const end = text.at(-1) ?? ''
    if (!(links && /\s/.test(end)) && !(typography && /[\s"').]/.test(end))) return
    const to = entered ? at : this.input.caret?.f
    const p = to && this.para(to.pa)
    if (!to || !p || p.ro || p.pid === undefined || p.code !== undefined) return
    const before = this.plainText(p, to.o) + (entered ? '\n' : '')
    const markdown = this.client.info?.imported === 'markdown'
    const found = links && /\s/.test(end) ? typedLinks(before, markdown) : []
    if (found.length) return void this.linkTyped(to.pa, p, found, this.history[this.history.length - 1]).catch((e) => console.error('[office-engine] link failed', e))
    const r = typography ? retyped(before, lang) : null
    if (!r) return
    const runs = p.runs as RRun[]
    const [left, rest] = splitRuns(runs, r.at)
    const [mid, right] = splitRuns(rest, r.end - r.at)
    const ins = r.sup ? formatRange(mid, 0, plen(mid), { va: 'sup' }, { va: 'sup' }) : [{ ...mid[0], text: r.text! }]
    const by = plen(ins) - plen(mid)
    const moved = (x: Pos): Pos => (x.pa === to.pa && x.o >= r.end ? { ...x, o: x.o + by } : x)
    const now = this.input.caret ?? { a: to, f: to }
    this.replace([to.pa], [this.withRuns(p, normalize([...left, ...ins, ...right]))], { a: moved(now.a), f: moved(now.f) }, r.sup ? { label: 'format' } : { label: 'autoformat', keep: [r.at, plen(right)] })
    // (French: the space inside the closing quote ends the address before it)
    const quoted = links && r.text?.startsWith('\u00A0') ? typedLinks(before.slice(0, r.at) + '\u00A0', markdown) : []
    const next = quoted.length ? this.para(to.pa) : undefined
    if (next) void this.linkTyped(to.pa, next, quoted, this.history[this.history.length - 1]).catch((e) => console.error('[office-engine] link failed', e))
  }

  /** once no word is composed: the paragraph under one is not built anew. The editor taken away meanwhile, none is any more */
  private async composedAll() {
    while (this.input.isComposing && this.input.attached) await new Promise((r) => setTimeout(r, 50))
  }

  /**
   * The addresses `links` typed in paragraph `p` made links, one step of Undo. The document takes an address in its own
   * time: by then the paragraph can stand elsewhere, and what was typed (`step`) can be undone or changed: it stays then.
   */
  private async linkTyped(pa: string, p: Paragraph, links: TextLink[], step: Entry | undefined) {
    const at = this.paraPos({ pa, o: 0 })
    const text = runsText(p.runs as RRun[])
    const lks = await Promise.all(links.map((l) => this.client.call('docx.link', l.href).catch(() => undefined)))
    await this.composedAll()
    const to = at && this.posOf(at)
    const now = to && this.para(to.pa)
    const caret = this.input.caret
    if (!now || now.ro || !caret || !step || !this.history.includes(step) || this.future.length) return
    const plain = this.plainText(now, Infinity)
    let runs = now.runs as RRun[]
    links.forEach((l, i) => {
      const lk = lks[i]
      const word = text.slice(l.start, l.end)
      // (where it was typed; text put in before it moved it: where it is, when it is there once)
      const from = plain.startsWith(word, l.start) ? l.start : plain.indexOf(word)
      if (!lk || from < 0 || (from !== l.start && plain.indexOf(word, from + 1) >= 0)) return
      const [left, rest] = splitRuns(runs, from)
      const [mid, right] = splitRuns(rest, l.end - l.start)
      runs = [...left, ...mid.map((r) => linked(r, l.href, lk)), ...right]
    })
    if (runs === now.runs) return
    // (drawn at once: no key asked for it, and a word whose composition began before the page was drawn anew would go with
    // the old paragraph)
    flushSync(() => {
      const focused = this.input.focused
      this.replace([to.pa], [this.withRuns(now, runs)], caret, { label: 'format', want: true })
      if (!focused) this.pendingNoRefocus = true
    })
  }

  /** `at`: the selection the link is for (the dialog takes the focus, and the page's selection may not be known by then) */
  async setLink(url: string | null, at: Sel | null = this.input.sel()) {
    let sel = at
    if (!sel) return
    // a caret inside a link: the whole link is meant (Remove, a new address), the caret stays where it is
    const caret = sel
    const inLink = collapsed(sel) ? linkSpan((this.para(sel.a.pa)?.runs ?? []) as RRun[], sel.a.o) : null
    if (inLink) sel = { a: { pa: sel.a.pa, o: inLink[0] }, f: { pa: sel.a.pa, o: inLink[1] } }
    if (!collapsed(sel)) sel = this.wholeFieldLinks(sel)
    if (!url) {
      this.patchRuns(sel, (r) => (r.t === 'text' ? unlinked(r) : { ...r, href: undefined, lk: undefined }), caret, {})
      return
    }
    const href = typedHref(url)
    // (refused by the worker when following it could run code, javascript:, data:…, or reach outside: file:, C:\…)
    const lk = await this.client.call('docx.link', href)
    const style: RunSet = { ...LINK_LOOK }
    if (collapsed(sel) && !inLink) {
      const near = runAt((this.para(sel.a.pa)?.runs ?? []) as RRun[], sel.a.o)
      const s = (near && unlinked(near).s) ?? {}
      opInsertRuns(this, sel, [[{ t: 'text', text: url, href, lk, s: { ...s, ...LINK_LOOK }, d: style } as RRun]], { label: 'link', want: true } as ReplaceOpts)
      return
    }
    // (an object in the link that was goes with the new one; its look is not set)
    this.patchRuns(sel, (r) => (r.t === 'text' ? linked(r, href, lk) : r.t === 'img' ? { ...r, href, lk } : { ...r, lk }), caret, { lk })
  }

  /**
   * `sel` with a link made by a field taken whole where it is taken in part: such a link is its field, which stays or
   * goes as one.
   */
  private wholeFieldLinks(sel: Sel): Sel {
    const [s, e] = ordered(this, sel)
    const out = [s, e].map((at, end) => {
      const runs = (this.para(at.pa)?.runs ?? []) as RRun[]
      let pos = 0
      const spans = runs.map((r) => ({ a: pos, b: (pos += rlen(r)), link: r.lk?.startsWith('f:') ? r.lk : undefined }))
      let k = spans.findIndex((x) => (end ? x.a < at.o && at.o <= x.b : x.a <= at.o && at.o < x.b))
      const link = spans[k]?.link
      if (!link) return at
      while (spans[k + (end ? 1 : -1)]?.link === link) k += end ? 1 : -1
      return { pa: at.pa, o: end ? spans[k].b : spans[k].a }
    })
    return { a: out[0], f: out[1] }
  }

  /** applies `fn` to the text runs inside the selection; `caret`: the selection afterwards; `link`: the link put there, if any */
  private patchRuns(sel: Sel, fn: (r: RRun) => RRun, caret = sel, link?: { lk?: string }) {
    const r = this.selectedParas(sel)
    if (!r) return
    /** where the marks of fields that go with their link were, by paragraph */
    const gone = new Map<string, number[]>()
    let pas = r.pas
    let next = pas.map((pa, i) => {
      const p = this.para(pa)!
      const a = i === 0 ? r.s.o : 0
      const b = i === r.pas.length - 1 ? r.e.o : plen(p.runs as RRun[])
      const [left, rest] = splitRuns(p.runs as RRun[], a)
      const [mid, right] = splitRuns(rest, b - a)
      // (`link`: the pictures, fields and marks in a link too: what a link is taken off must not stay in it)
      let runs = [...left, ...mid.map((x) => (x.t === 'text' || (link && x.lk) ? fn(x) : x)), ...right]
      // (a link made by a field is its marks: taken out here, in the model, as they count as characters there)
      const dead = link ? deadFields(p.runs as RRun[], runs) : undefined
      if (dead?.size) {
        let o = 0
        const at: number[] = []
        runs.forEach((x, k) => {
          if (dead.has(k)) at.push(o)
          o += rlen(x)
        })
        gone.set(pa, at)
        runs = runs.filter((_, k) => !dead.has(k))
      }
      return this.withRuns(p, runs)
    })
    if (link) ({ pas, next } = this.linkBreaks(r, next, link.lk))
    // (converted again: how the text looks under a link, or without one, is what the file written says)
    const moved = (at: Pos): Pos => ({ pa: at.pa, o: at.o - (gone.get(at.pa)?.filter((o) => o < at.o).length ?? 0) })
    // (taking a field's marks out is part of the link's change, not of the text: it is not tracked)
    this.replace(pas, next, gone.size ? { a: moved(caret.a), f: moved(caret.f) } : caret, { label: gone.size ? 'unlink' : 'format', want: true })
  }

  /**
   * What an edit of the link over `r` (to `lk`, or to none) does to the page breaks, which a save writes in the link
   * the model names (`br.lk`). A break in a link inside the selection is treated as an object in a link is. At each end
   * of the selection, where the link there is taken off: the breaks next to it that are in that link, through parts with
   * no runs, stay where a run still in the link stands beyond them (they are inside what is left of it). Otherwise
   * nothing but breaks is left of the link on that side, and they go with the text: no link is left around bare breaks,
   * which nobody could see or select. `next`: the parts `r.pas`, their runs done; returned with every part whose break
   * changes.
   */
  private linkBreaks(r: { pas: string[]; s: { pa: string; o: number }; e: { pa: string; o: number } }, next: Paragraph[], lk: string | undefined) {
    const pas = [...r.pas]
    const out = [...next]
    const relink = (p: Paragraph): Paragraph => {
      const { lk: _lk, ...br } = p.br!
      return { ...p, br: lk ? { ...br, lk } : br, edited: true }
    }
    const runsOf = (p: Paragraph) => (p.runs as RRun[]).filter((x) => rlen(x))
    // what is selected, in order: the link of each break and run
    const links = r.pas.flatMap((pa, i) => {
      const p = this.para(pa)!
      const a = i === 0 ? r.s.o : 0
      const b = i === r.pas.length - 1 ? r.e.o : plen(p.runs as RRun[])
      const br = i && this.para(r.pas[i - 1])!.pid === p.pid ? p.br : undefined
      if (br?.lk && br.lk !== lk) out[i] = relink(out[i])
      return [...(br ? [br.lk] : []), ...runsOf({ ...p, runs: sliceRunsOf(p, a, b) }).map((x) => x.lk)]
    })
    const outward = (by: -1 | 1, from: string, gone: string) => {
      const passed: [string, Paragraph][] = []
      for (let at = from, p = this.para(at)!; ; ) {
        const to = shiftPa(at, by)
        const q = this.para(to)
        if (!q || q.pid !== p.pid) break
        // (the break between the two parts is the later one's)
        const [where, part] = by < 0 ? [at, p] : [to, q]
        if (part.br?.lk !== gone) break
        passed.push([where, part])
        const runs = runsOf(q)
        if (runs.length) {
          if (runs[by < 0 ? runs.length - 1 : 0].lk === gone) return
          break
        }
        at = to
        p = q
      }
      for (const [where, part] of passed) {
        const i = pas.indexOf(where)
        if (i >= 0) out[i] = relink(out[i])
        else if (by < 0) {
          pas.unshift(where)
          out.unshift(relink(part))
        } else {
          pas.push(where)
          out.push(relink(part))
        }
      }
    }
    const first = links[0]
    const last = links[links.length - 1]
    if (first && first !== lk && r.s.o === 0) outward(-1, r.s.pa, first)
    if (last && last !== lk && r.e.o === plen(this.para(r.e.pa)!.runs as RRun[])) outward(1, r.e.pa, last)
    return { pas, next: out }
  }

  insertPageBreak() {
    const sel = this.input.sel()
    if (!sel) return
    const p = this.para(sel.f.pa)
    if (!p || sel.f.pa.includes('.')) return
    const o = outOfInstruction(p.runs as RRun[], sel.f.o, true)
    const [l, r] = splitRuns(p.runs as RRun[], o)
    const [a, b] = this.split(p, l, r, false)
    const b2 = { ...b, pb: true, pd: { ...(b.pd ?? {}), pageBreak: true } }
    this.replace([sel.f.pa], [a, b2], { a: { pa: shiftPa(sel.f.pa, 1), o: 0 }, f: { pa: shiftPa(sel.f.pa, 1), o: 0 } }, { label: 'pagebreak', want: true, keep: [o, plen(r)] })
  }

  /** scales the selected image (factor) or fits it to the page width */
  resizeImage(f: number | 'fit') {
    const sel = this.input.sel()
    if (!sel) return
    const [s] = ordered(this, sel)
    const changed = this.patchObjects(sel, (x) => {
      // (a picture that is not in the document is as large as its words)
      if (x.t !== 'img' || x.away !== undefined || this.refused(x, 'size')) return x
      // (a turned picture fits by its turned frame)
      const k = f === 'fit' ? this.roomAt(s.pa) / turnedSize(x.w, x.h, x.look?.rot).w : f
      return { ...x, w: +(x.w * k).toFixed(1), h: +(x.h * k).toFixed(1), resized: true }
    })
    if (changed) this.pendingSel = { a: s, f: { ...s, o: s.o + 1 } }
  }

  /** whether it changed anything: a command that changes nothing is no step to undo, and nothing to send */
  private patchObjects(sel: Sel, fn: (x: Inline) => Inline): boolean {
    const [s, e] = ordered(this, sel)
    const p = this.para(s.pa)
    if (!p || s.pa !== e.pa) return false
    const [left, rest] = splitRuns(p.runs as RRun[], s.o)
    const [mid, right] = splitRuns(rest, e.o - s.o)
    const next = (mid as Inline[]).map(fn)
    if (next.every((x, i) => x === mid[i])) return false
    this.replace([s.pa], [this.withRuns(p, [...left, ...next, ...right] as RRun[])], sel, { label: 'image' })
    return true
  }

  pasteRich(sel: Sel, data: DataTransfer): boolean {
    // into a code block: the plain text, its lines kept in the block
    if (this.para(sel.a.pa)?.code !== undefined) return false
    const html = data.getData('text/html')
    const own = this.clips.find(html, data.getData('text/plain'))
    if (own) {
      this.together(() => this.insertClip(sel, own))
      return true
    }
    const inCell = sel.a.pa.includes('.') || sel.f.pa.includes('.')
    const failed = (e: Error) => console.error('[office-engine] paste failed', e)
    const read = (tables: boolean, source = html, cells = false) => {
      const pictures: Pictures = { named: this.client.info?.imported === 'markdown', left: 0 }
      return { items: htmlToParas(source, true, { tables, paste: true, pictures, cells }), left: pictures.left }
    }
    const told = ({ left }: { left: number }) => left && this.onPicturesLeft?.(left)
    // cells into cells (before the pictures: a spreadsheet gives one of its cells along with them)
    const whole = inCell && html ? read(true) : undefined
    const cells = whole && cellsOnly(whole.items)
    const first = cells && this.fillFrom(sel)
    if (first !== undefined) {
      told(whole!)
      void this.pasteCells(first, cells!, () => this.pasteItems(sel, read(false).items)).catch(failed)
      return true
    }
    const files = Array.from(data.files ?? []).filter((f) => f.type.startsWith('image/'))
    // A spreadsheet or a word processor gives a picture of what was copied along with it: the picture is taken only when
    // the HTML says no more than that there is one (nor does its alternative text: this reads without `pictures`).
    const says = (p: PastedPara) => !!p.table || p.runs.some((r) => r.t !== 'img' && (r.t !== 'text' || r.text.trim()))
    if (files.length && !(html && htmlToParas(html, true, { tables: !inCell, paste: true }).some(says))) {
      void this.insertImages(files, sel)
      return true
    }
    if (!html) return false
    // tables are made at top level only: in a cell a pasted table is lines of text
    const put = (source: string) => {
      const pasted = read(!inCell, source, !inCell && this.keepsCells())
      const { items } = pasted
      told(pasted)
      if (!items.length) return false
      // (a word out of a heading or an item is a word)
      if (items.length === 1 && isPartOfPara(source)) items[0] = { runs: items[0].runs, table: items[0].table }
      void this.pasteItems(sel, items).catch(failed)
      return true
    }
    // (of one picture among text, the HTML may only name a file on its author's computer: the picture given is that one)
    if (files.length === 1 && html.match(/<img\b/gi)?.length === 1 && /<img\b[^>]*\ssrc\s*=\s*["']file:/i.test(html)) {
      void dataAddress(files[0])
        .then((url) => put(html.replace(/(<img\b[^>]*\ssrc\s*=\s*)(["'])file:[^"']*\2/i, `$1"${url}"`)))
        .catch(failed)
      return true
    }
    return put(html)
  }

  /** the paragraphs kept at a copy, put in at `sel` (see own-clipboard.ts) */
  private insertClip(sel: Sel, clip: Clip) {
    const inCell = sel.a.pa.includes('.') || sel.f.pa.includes('.')
    // cells into cells, each into the one at its place
    const [table] = clip.blocks
    if (inCell && table.t === 'tbl' && clip.blocks.length === 2 && !plen((clip.blocks[1] as Paragraph).runs as RRun[]) && table.rows.flatMap((r) => r.cells).length > 1) {
      const first = this.fillFrom(sel)
      if (first !== undefined) {
        const clean = this.cleaner(clip, false)
        const item: PastedPara = {
          runs: [],
          table: table.rows.map((r) => r.cells.map((c) => ({ colSpan: c.colSpan, rowSpan: c.rowSpan, paras: c.blocks.flatMap((b) => (b.t === 'p' ? [{ runs: clean(b) }] : [])) }))),
        }
        void this.pasteCells(first, item, async () => this.insertClip(sel, { ...clip, blocks: textBlocks(clip.blocks) }), true)
        return
      }
    }
    let following: string | undefined
    if (!collapsed(sel)) {
      const over = typedOver(this, sel)
      if (!this.removable(over.sel)) return
      following = over.next
      opDelete(this, over.sel)
      const at = this.pendingSel!.f
      sel = { a: at, f: at }
    }
    const plan = planAt(this, sel, clip.blocks.length > 1)
    if (!plan) return
    const p = plan.paras[0] as Paragraph
    const { pa, o } = plan.at
    if (p.code !== undefined) return opInsert(this, sel, docxToText(clip.blocks))
    const [left, right] = splitRuns(p.runs as RRun[], o)
    // (a cell holds no table of its own here: a table pasted into one is its paragraphs)
    const items = pa.includes('.') ? textBlocks(clip.blocks) : clip.blocks
    const tables = items.some((b) => b.t === 'tbl')
    // (tables are written without comparing the paragraphs, which is what marks inserted text: it is marked here)
    const clean = this.cleaner(clip, tables)
    // pasted runs join the comment threads covering both sides of the paste, beside those they bring
    const around = marksAt(p.runs as RRun[], o)
    const joined = (q: Paragraph) => clean(q).map((r) => (around ? { ...r, cm: [...new Set([...(r.cm ?? []), ...around])] } : r))
    const adopt = this.adopter(clip)
    const closed = items.slice(0, -1)
    const last = items[items.length - 1] as Paragraph
    const tail = joined(last) as RRun[]
    const at = (i: number, offset: number) => {
      const pos = { pa: shiftPa(pa, i), o: offset }
      return { a: pos, f: pos }
    }
    const opts = { label: 'paste', want: true, keep: [o, plen(right)] as [number, number] }
    if (!closed.length) {
      const runs = normalize([...left, ...tail, ...right])
      // (a whole paragraph put into an empty one looks as it did; an item stays one of its list, see `takesKind`)
      const next = clip.whole && !plen(p.runs as RRun[]) && !p.pb && this.takesKind(sel, { list: listOf(last) }) ? { ...adopt(last, runs as Inline[]), orig: this.origOf(p) } : this.withRuns(p, runs)
      this.replace([pa], [next], at(0, o + plen(tail)), opts)
      return
    }
    const mid = closed.map((b) => (b.t === 'tbl' ? this.broughtTable(b, clip, clean, adopt) : adopt(b as Paragraph, joined(b as Paragraph))))
    const lead = closed[0]
    const c = this.container(pa)!
    /** `p` stays the paragraph the text before the caret is in, as at an Enter */
    const stays = (c.list[c.at - 1] as Paragraph | undefined)?.pid === p.pid || (plen(left) > 0 && (lead.t !== 'p' || alikeLook(lead, p)))
    let out: Block[]
    let end: { i: number; o: number }
    if (stays) {
      const first = lead.t === 'p' ? [...left, ...(mid[0] as Paragraph).runs] : left
      const [a, b] = this.split(p, first as RRun[], normalize([...tail, ...right]), false)
      this.movesText([p], [a, b].map((x) => [x.pid!, linesOf([x])]), o)
      out = [a, ...mid.slice(lead.t === 'p' ? 1 : 0), b]
      end = { i: out.length - 1, o: plen(tail) }
    } else {
      const head = mid[0]
      if (head.t === 'p' && plen(left)) mid[0] = { ...head, runs: normalize([...left, ...(head.runs as RRun[])]) as Inline[], orig: this.origOf(p), caret: undefined }
      // (pasted over paragraphs selected whole, up to the start of the next one: that one is there already)
      const over = following !== undefined && !tail.length && !left.length && !right.length && !!this.para(shiftPa(pa, 1))
      const rest: Paragraph = { ...this.withRuns(p, normalize([...tail, ...right])), ...(plen(left) ? { orig: [] } : {}) }
      out = over ? mid : [...mid, rest]
      end = over ? { i: out.length, o: 0 } : { i: out.length - 1, o: plen(tail) }
    }
    if (tables) this.replaceBlocks(c.at, 1, out, at(end.i, end.o))
    else this.replace([pa], out as Paragraph[], at(end.i, end.o), opts)
  }

  /**
   * The runs of a paragraph of `clip` as they go into the document now: what it can have once only and has, the comments
   * it has elsewhere and, of a copy, the marks of tracked changes are left out. `marked`: text is marked as inserted here
   * (`replace` does that for text, not for objects).
   */
  private cleaner(clip: Clip, marked: boolean) {
    const has = held(this.st.blocks)
    // (moved while changes are tracked: what moves is still where it was)
    if (clip.moved && this.tracking) for (const [key, n] of held(clip.blocks)) has.set(key, (has.get(key) ?? 0) - n)
    const brought = new Set<string>()
    const mark = this.tracking ? this.mark() : undefined
    const asWas = clip.cut && !this.tracking
    // (a copied field is another field: by its number its result would count as shown already, beside the one copied)
    const fields = new Map<number, number>()
    const field = (n: number) => fields.get(n) ?? (fields.set(n, -this.nextPid++), fields.get(n)!)
    // (a copy of text read from Markdown gets marks of its own: beside the one it was copied from, it is a second one)
    const paste = Math.random().toString(36).slice(2, 8)
    // (not of a title that came with a paste: it says itself what it is)
    const again = (mk: string) => mk.split(' ').map((id) => (titleMarks(id).length ? id : `${id.split('~', 1)[0]}~${paste}`)).join(' ')
    const there = (key: string) => (has.get(key) ?? 0) > 0 || brought.has(key)
    return (p: Paragraph): Inline[] => {
      let runs = p.runs as RRun[]
      // (a mark of a note's own goes with its reference)
      for (const m of this.noteMarks(p).reverse()) {
        const ref = runAt(p.runs as RRun[], m.at + 1) as Inline | undefined
        const key = ref && onceKey(ref)
        if (key && there(key)) runs = [...splitRuns(runs, m.at)[0], ...splitRuns(runs, m.end)[1]]
      }
      return (runs as Inline[]).flatMap((r): Inline[] => {
        if ((p.ro && r.t !== 'text') || (r.tc?.k === 'del' && !asWas)) return []
        const key = onceKey(r)
        if (key) {
          if (there(key)) return []
          brought.add(key)
        }
        const out = { ...r }
        const cm = r.cm?.filter((id) => !((has.get(`cm:${id}`) ?? 0) > 0))
        if (cm?.length) out.cm = cm
        else delete out.cm
        if (!asWas) delete out.tc
        if (mark && (out.t !== 'text' || marked)) out.tc = mark
        if (out.t === 'text' && out.mk && !asWas) out.mk = again(out.mk)
        if (out.t === 'text' && out.fn !== undefined) out.fn = field(out.fn)
        // (the room a mark took for the numbers of the pages it stood among)
        if (out.t === 'text' || out.t === 'ref') delete out.hold
        return [out]
      })
    }
  }

  /** a paragraph of `clip` as one of the document: with what it had, written as the paragraph of the file it was made from */
  private adopter(clip: Clip) {
    const pids = new Map<number, number>()
    const claimed = new Set<number>()
    for (const b of this.st.blocks) if (b.t === 'p') for (const pid of b.orig ?? []) claimed.add(pid)
    // (where the paragraphs are now, read once: asked of each in turn, a long paste takes its square)
    const there = clip.cut ? this.places() : undefined
    return (q: Paragraph, runs: Inline[]): Paragraph => {
      // (the parts a page break cuts a paragraph into stay one)
      const part = pids.has(q.pid!)
      const pid = pids.get(q.pid!) ?? this.nextPid++
      pids.set(q.pid!, pid)
      // (cut whole and not put anywhere yet: its bookmarks go with it)
      const moves = clip.cut && !part && !claimed.has(q.pid!) && !there!.has(q.pid!)
      return {
        ...q, runs, pid, from: q.from ?? q.pid, orig: moves ? this.origOf(q) : [], edited: true, ver: 0, end: undefined, holds: undefined, ro: undefined,
        ...(part ? {} : { pb: false, br: undefined }), ...(moves ? {} : { bm: undefined, bmAt: undefined }), caret: runs.length ? undefined : q.caret,
      }
    }
  }

  /**
   * A table of `clip` as one of the document. One of the file that was cut and is nowhere now is that table again, as
   * after an undo; any other is new, its cells with the fill and the lines they showed.
   */
  private broughtTable(t: Table, clip: Clip, clean: (p: Paragraph) => Inline[], adopt: (q: Paragraph, runs: Inline[]) => Paragraph): Table {
    const moves = clip.cut && t.item !== undefined && !this.st.blocks.some((x) => x.t === 'tbl' && x.item === t.item)
    const rows = t.rows.map((row) => ({
      ...row,
      ...(moves ? {} : { src: undefined, made: true }),
      cells: row.cells.map((c) => ({
        ...c,
        ...(moves ? {} : { src: undefined, own: undefined, made: true, set: { shd: true, borders: true, vAlign: true } }),
        blocks: c.blocks.map((b) => (b.t === 'p' ? adopt(b, clean(b)) : b)),
      })),
    }))
    // (a new table is written left to right: shown as it will be saved)
    return { ...t, rows, tid: this.nextPid++, ...(moves ? {} : { item: undefined, look: undefined, bidi: undefined }) }
  }

  /**
   * The first paragraph of the cell that cells pasted at `sel` go into from: the first one selected. Undefined: they
   * cannot take the place of cells (not all in one table, or it holds text that is read only)
   */
  private fillFrom(sel: Sel): number | undefined {
    const r = this.cellRange(sel)
    if (!r || r.t.rows.some((row) => row.cells.some((c) => c.blocks.some((b) => b.t === 'p' && (b.ro || b.pid === undefined))))) return undefined
    return cellsIn(r.t, r.rect)[0]?.cell.blocks.find((b): b is Paragraph => b.t === 'p')?.pid
  }

  /**
   * Cells pasted into a table: each in the cell at its place, from the one that holds `pid`. `flat` pastes them as text:
   * where the table would have too many columns, or a cell that they go into holds a table, which would go with its text.
   */
  private async pasteCells(pid: number, item: PastedPara, flat: () => Promise<void>, ready = false) {
    const caret = (): Sel | null => {
      const pa = this.locate(pid)[0]?.pa
      return pa === undefined ? null : { a: { pa, o: 0 }, f: { pa, o: 0 } }
    }
    /** the table with the cells in it; null: it cannot take them */
    const fill = (r: { t: Table; rect: CellRect }, blocks: (paras: PastedPara[]) => Block[], put: (cell: TableCell, blocks: Block[]) => Block[]) => {
      let holds = false
      const seeds = item.table!.map((row) => row.map((c) => ({ blocks: blocks(c.paras), colSpan: c.colSpan, rowSpan: c.rowSpan })))
      const filled = fillCells(r.t, r.rect.r0, r.rect.g0, seeds, (c) => this.cellPara(c), (cell, now) => {
        holds ||= cell.blocks.some((b) => b.t !== 'p')
        return holds ? cell.blocks : put(cell, now)
      })
      return holds ? null : filled
    }
    const before = this.cellRange(caret())
    // (asked first: the paste as text takes the links and pictures itself)
    if (!before || !fill(before, () => [], (cell) => cell.blocks)) return flat()
    if (!ready) await this.resolvePasted(caret()!, [item])
    // (the links and pictures took a while: the table may stand elsewhere, or be gone)
    const at = caret()
    const now = at && this.cellRange(at)
    if (!now) return
    const lines = (paras: PastedPara[]): Block[] => {
      const out = paras.filter((q) => !q.table).map((q): Paragraph => ({ t: 'p', ps: {}, runs: q.runs }))
      return out.every(blankPara) ? [] : out
    }
    const mark = this.tracking ? this.mark() : undefined
    const filled = fill(now, lines, (cell, blocks) => this.refilled(cell, blocks, mark))
    if (!filled) return flat()
    const [ri, ci] = filled.at
    const { blocks } = filled.t.rows[ri].cells[ci]
    const end = { pa: `${now.bi}.${ri}.${ci}.${blocks.length - 1}`, o: plen((blocks[blocks.length - 1] as Paragraph).runs as RRun[]) }
    this.replaceBlocks(now.bi, 1, [{ ...filled.t, tid: now.t.tid ?? this.nextPid++ }], { a: end, f: end })
  }

  /** links the document takes and pictures it stores, for every run of the pasted paragraphs (cells too) */
  private async resolvePasted(sel: Sel, items: PastedPara[]) {
    const links = new Map<string, string | undefined>()
    /** each paragraph, and the width its pictures may have: in a cell of a pasted table, the cell's (see `tableFromRows`) */
    const all: [PastedPara, number][] = []
    const collect = (ps: PastedPara[], room: number) =>
      ps.forEach((p) => {
        all.push([p, room])
        if (!p.table) return
        const cols = shareWidth(columnsIn(p.table), room, p.cols)
        placedCells(p.table, (c, g) => collect(c.paras, Math.max(1, cols.slice(g, g + c.colSpan).reduce((a, b) => a + b, 0) - 10.8)))
      })
    collect(items, this.roomAt(ordered(this, sel)[0].pa))
    // (a copy of text read from Markdown gets marks of its own: beside the one it was copied from, it is a second one)
    const paste = Math.random().toString(36).slice(2, 8)
    // (a tracked paste: its text is marked by what compares the paragraphs, which marks no picture)
    const inserted = this.tracking ? { tc: this.mark() } : {}
    // (a title goes along as it is: but not beside the mark it is the title of, which says it in this file)
    const titles = this.client.info?.titles
    const again = (mk: string) => {
      const ids = mk.split(' ')
      const said = titles ? ids.map((id) => titles[id.split('~', 1)[0]]) : []
      return ids.filter((id) => !said.includes(id)).map((id) => (titleMarks(id).length ? id : `${id.split('~', 1)[0]}~${paste}`)).join(' ')
    }
    for (const [p, room] of all) {
      for (const r of p.runs) if (r.t === 'text' && r.mk) r.mk = again(r.mk)
      const runs: Inline[] = []
      for (const r of p.runs) {
        if (r.t === 'text' && r.href) {
          if (!links.has(r.href)) links.set(r.href, await this.client.call('docx.link', r.href).catch(() => undefined))
          // a link the document does not take is pasted as its text
          const lk = links.get(r.href)
          runs.push(lk ? { ...r, lk } : { ...r, href: undefined })
        } else if (r.t === 'img' && r.away !== undefined) {
          const to = r.href ?? webAddress(r.away)
          const lk = to ? (links.get(to) ?? (await this.client.call('docx.link', to).catch(() => undefined))) : undefined
          if (to) links.set(to, lk)
          // (only a Markdown file can name a picture by its address: elsewhere it is its words)
          if (this.client.info?.imported !== 'markdown') runs.push({ t: 'text', text: awayWords({ alt: r.alt, away: r.away }), s: lk ? { ...LINK_LOOK } : {}, ...(lk ? { href: to, lk } : {}) })
          else {
            const { href, mk, ...rest } = r
            runs.push({ ...rest, ...(mk ? { mk: again(mk) } : {}), ...(lk ? { lk, ...(href ? { href } : {}) } : {}) })
          }
        } else if (r.t === 'img') {
          const blob = dataBlob(r.target)
          const refused: string[] = []
          const added = blob && (await this.addPicture(blob, refused))
          if (refused.length) this.refusedPictures(refused)
          if (!added) continue
          const dims = r.w && r.h ? { w: r.w / 0.75, h: r.h / 0.75 } : added.dims
          const { own: _own, ...rest } = r as typeof r & { own?: string }
          runs.push({ ...rest, target: added.path, rid: added.rid, ...this.fitted(dims, sel.a.pa, room), ...inserted })
        } else runs.push(r)
      }
      p.runs = runs
    }
  }

  private async pasteItems(sel: Sel, items: PastedPara[]) {
    await this.resolvePasted(sel, items)
    // (a heading stays one: a document without the style gets it, as from the style menu)
    const [from, to] = ordered(this, sel)
    const whole = !from.o && (to.o === plen((this.para(to.pa)?.runs ?? []) as RRun[]) || (!to.o && to.pa !== from.pa))
    if (items.length > 1 || (whole && this.takesKind(sel, items[0]))) {
      const same = this.keepsLook(sel, items.length)
      for (const n of new Set(items.map((p, i) => (same(i) ? undefined : p.heading)))) if (n && !this.headingId(n)) await this.canonId(`h${n}` as CanonStyle).catch(() => undefined)
    }
    // a table needs the paragraph split where it goes: the selection is deleted first
    let tail: number | undefined
    if (items.some((p) => p.table) && !collapsed(sel)) {
      const [s, e] = ordered(this, sel)
      const ends = !!items[items.length - 1].table
      // (from the middle of a paragraph too: text would join the two, a table stands between them)
      const over = typedOver(this, ends ? { a: { pa: s.pa, o: 0 }, f: e } : sel)
      // (nothing of the last paragraph was selected: it stays as it is, behind the table or the text after it. While
      // suggesting the paragraphs stay anyway: their ends are marked as deleted too)
      const apart = over.next !== undefined && !(ends && this.tracking)
      if (apart && ends) tail = this.para(over.next!)?.pid
      opDelete(this, apart ? { a: s, f: over.sel.f } : sel)
      sel = { a: s, f: s }
    }
    let at = sel
    for (let i = 0; i < items.length; ) {
      if (items[i].table) {
        const caret = this.pasteTable(at, items[i].table!, items[i].cols, i === items.length - 1 ? tail : undefined)
        if (caret) at = caret
        i++
        continue
      }
      let j = i
      while (j < items.length && !items[j].table) j++
      this.pasteParas(at, items.slice(i, j))
      at = this.pendingSel ?? at
      i = j
    }
  }

  /**
   * One paragraph pasted alone into the empty one at `sel`: whether that one becomes the list item or the heading it is.
   * Not an item (it stays one of its own list), nor a heading made an item; not a part a page break cuts a paragraph
   * into, as the rest of it would change along; nor where the text that was there stays, struck out.
   */
  private takesKind(sel: Sel, { list }: { list?: unknown }): boolean {
    const [{ pa }] = ordered(this, sel)
    const p = this.para(pa)
    const c = this.container(pa)
    if (!p || !c || listOf(p) || (list && (p.ps.outline ?? 9) < 9) || (this.tracking && !collapsed(sel))) return false
    // (a table cell of a Markdown file holds text only)
    if (c.cell && this.client.info?.imported === 'markdown') return false
    return !samePara(c.list[c.at - 1], p) && !samePara(c.list[c.at + 1], p)
  }

  /** the document's style for headings of that level */
  private headingId = (n: number) => this.styles.find((s) => s.canon === `h${n}` || s.name.toLowerCase() === `heading ${n}`)?.id

  /** the one a pasted heading gets, if the document has it */
  private headingOf = (p: PastedPara | undefined) => (p?.heading ? this.headingId(p.heading) : undefined)

  /** the paragraph with the alignment the pasted text has in its page (a Markdown file has none to give) */
  private aligned(p: Paragraph, align: PastedPara['align']): Paragraph {
    if (!align || align === (p.ps.align ?? (p.ps.bidi ? 'right' : 'left')) || this.client.info?.imported === 'markdown') return p
    return { ...p, pd: { ...p.pd, align }, ps: { ...p.ps, align } }
  }

  /**
   * Which of `n` pasted paragraphs become part of one that is there, and leave its look alone: none, but while changes
   * are tracked. Formatting is not tracked, so a paste that is rejected would leave the look of the paragraph that stays
   * (see `resolveMarks`): the one pasted into at its start, else the first one.
   */
  private keepsLook(sel: Sel, n: number): (i: number) => boolean {
    if (!this.tracking) return () => false
    const [s] = ordered(this, sel)
    const last = !s.o && !!this.para(s.pa)?.runs.some((r) => r.tc?.k !== 'ins')
    return (i) => (i === 0 && !(last && collapsed(sel))) || (i === n - 1 && (last || !collapsed(sel)))
  }

  private pasteParas(sel: Sel, paras: PastedPara[]) {
    const lines = paras.map((p) => p.runs as RRun[])
    const at = this.para(ordered(this, sel)[0].pa)
    const into = at?.sid
    const alone = paras.length === 1 && this.takesKind(sel, paras[0])
    const same = this.keepsLook(sel, paras.length)
    const props = paras.map((p, i) => {
      if (paras.length === 1 && !alone) return undefined
      // a paragraph after a list item is split from it and would stay an item
      const leaves = !p.list && i > 0 && !!paras[i - 1].list
      const h = this.headingOf(p)
      // one after a heading is split from it too, and would be one: it has the style of the paragraph pasted into, unless
      // the heading's style says which one follows
      const over = h || i === 0 ? undefined : this.headingOf(paras[i - 1])
      // (of another document of ours: see core/docx/own-para.ts)
      const own = p.own
      const named = own?.style ? this.styles.find((s) => s.name === own.style)?.id : undefined
      // (a line split off one that was given a look of its own does not go on in it)
      const past = !own && i > 0 ? paras[i - 1].own : undefined
      // a further paragraph of a list item stands where the item's text does (half an inch a level, as the lists made here)
      const under = p.under ? 36 * (Math.min(8, p.under.level ?? 0) + 1) : undefined
      // (what comes after one is split from it, and has the indent of the paragraph pasted into again)
      const back = under === undefined && !!paras[i - 1]?.under
      // (nor is one after a centered one centered: it stands as the paragraph pasted into. What our own copy says is above)
      const align = own || same(i) ? undefined : p.align
      const straight = !paras[i - 1]?.own && !!paras[i - 1]?.align && align !== paras[i - 1].align
      if (!h && !p.list && !leaves && !over && !own && !past && !back && under === undefined && !align && !straight) return undefined
      // (an empty line that ends what is pasted over paragraphs selected whole is the paragraph after them: nothing is
      // made of it, or it would stand there as one more)
      if (i === paras.length - 1 && !p.runs.length && !p.list && !h && under === undefined && typedOver(this, sel).next !== undefined) return undefined
      return (q: Paragraph) => {
        if (straight) {
          const { align: _of, ...pd } = q.pd ?? {}
          q = { ...q, pd: at?.pd?.align === undefined ? pd : { ...pd, align: at.pd.align }, ps: { ...q.ps, align: at?.ps.align } }
        }
        q = this.aligned(q, align)
        const plain = over !== undefined && q.sid === over
        const pd: ParaDirty = h ? restyled(q, h) : plain ? { ...q.pd, style: into ?? '', pageBreak: false } : { ...q.pd }
        // (a heading after a heading is not the second half of it: its style says whether it starts a page)
        if (h && i > 0) pd.pageBreak = null
        if (p.list) {
          pd.list = p.list
          if (p.level) pd.ilvl = p.level
          else delete pd.ilvl
        } else if (leaves || under !== undefined) pd.list = 'none'
        if (under !== undefined || back) {
          pd.indL = under ?? at?.pd?.indL
          if (pd.indL === undefined) delete pd.indL
          q = { ...q, ps: { ...q.ps, indL: under ?? at?.ps.indL } }
        }
        if (named && !h) pd.style = named
        if (own) pd.align = own.align ?? null
        // (an indent is at the start of its paragraph: in one of the other direction it would change sides)
        if (own?.indL !== undefined && !p.list && under === undefined && !!own.rtl === !!at?.ps.bidi) pd.indL = own.indL
        else if (i > 0 && paras[i - 1].own?.indL !== undefined && !p.list && under === undefined) pd.indL = at?.ps.indL ?? 0
        if (past) pd.align = at?.pd?.align ?? null
        return { ...q, pd, sid: plain ? into : (h ?? named ?? q.sid), edited: true }
      }
    })
    // (what the paragraph's style and the document's defaults give the text is not in the HTML: the conversion says it)
    opInsertRuns(this, sel, lines, { label: 'paste', want: true }, props as unknown as ((p: RichParaLike) => RichParaLike)[])
  }

  /**
   * Whether the save writes what a table pasted has beside its text: the fill of its cells, their alignment, lists and
   * headings, the widths of its columns. That of a Markdown or HTML file does not: the table is not shown with them.
   */
  private keepsCells(): boolean {
    const as = this.client.info?.imported
    return !as || !SAVES_SOURCE.has(as)
  }

  /**
   * A table in place of the paragraph at the caret (split there); the caret after it, or null when nothing was pasted.
   * `tail`: the paragraph that comes after the table, where it is the next one: none is split off for that.
   */
  private pasteTable(sel: Sel, rows: PastedCell[][], cols?: PastedPara['cols'], tail?: number): Sel | null {
    const [s] = ordered(this, sel)
    const bi = Number(s.pa)
    const p = this.para(s.pa)
    if (!rows.length || s.pa.includes('.') || !p || p.pid === undefined) return null
    const behind = this.st.blocks[bi + 1]
    const onto = tail !== undefined && behind?.t === 'p' && behind.pid === tail ? behind : undefined
    const mk = () => this.emptyPara(onto ?? p)
    const kept = this.keepsCells()
    const cellBlocks = (paras: PastedPara[]): Block[] =>
      paras
        .filter((q) => !q.table)
        .map((q) => {
          const e = mk()
          if (!kept) return { ...e, runs: q.runs, edited: true }
          const h = this.headingOf(q)
          const pd: ParaDirty = h ? { ...e.pd, style: h, list: undefined } : q.list ? { ...e.pd, list: q.list, ...(q.level ? { ilvl: Math.min(8, q.level) } : {}) } : e.pd!
          return this.aligned({ ...e, runs: q.runs, pd, ...(h ? { sid: h } : {}), edited: true }, q.align)
        })
    const t: Table = { ...tableFromRows(rows.map((r) => r.map((c) => ({ blocks: cellBlocks(c.paras), colSpan: c.colSpan, rowSpan: c.rowSpan, fill: !kept || c.fill === '#ffffff' ? undefined : c.fill }))), this.widthAt(bi), mk, cols), tid: this.nextPid++ }
    // (a field is not cut by what goes between the two halves)
    const o = outOfInstruction(p.runs as RRun[], s.o, true)
    const [l, r] = splitRuns(p.runs as RRun[], o)
    if (onto && !plen(r)) {
      // (the paragraph emptied for it goes; between two tables it stays, or they would be one)
      const gone = this.isEmptyPara(bi) && this.st.blocks[bi - 1]?.t !== 'tbl'
      const pa = String(gone ? bi + 1 : bi + 2)
      const to = { a: { pa, o: 0 }, f: { pa, o: 0 } }
      this.replaceBlocks(gone ? bi : bi + 1, gone ? 1 : 0, [t], to)
      return to
    }
    let next: Block[]
    let caret: string
    if (!plen(l) && this.prevParaPid(bi) !== undefined && !(this.st.blocks[bi - 1] && sameBlock(this.st.blocks[bi - 1], p))) {
      // the caret was at the start of the paragraph (not of a part after a page break): the table goes before it
      next = [t, p]
      caret = String(bi + 1)
    } else {
      const [a, b] = this.split(p, l, r, false)
      this.movesText([p], [a, b].map((x) => [x.pid!, linesOf([x])]), o)
      next = [a, t, b]
      caret = String(bi + 2)
    }
    const to = { a: { pa: caret, o: 0 }, f: { pa: caret, o: 0 } }
    this.replaceBlocks(bi, 1, next, to)
    return to
  }

  // ---------------------------------------------------------------- styles

  /** applies a built-in style (Title, Heading 1…), creating it in the document when missing */
  async applyCanon(kind: CanonStyle) {
    const sel = this.input.sel()
    if (!sel) return
    let id = this.styles.find((s) => s.canon === kind)?.id
    let caret: Sel | null = null
    if (!id) {
      id = await this.canonId(kind)
      // adding the style took a while: the user may have typed on
      caret = this.input.readSel()
    }
    if (!id) return
    this.setPara({ style: id }, {}, sel)
    // the style goes to the paragraphs picked; the caret stays where the typing took it
    if (caret) this.pendingSel = caret
  }

  /** id of a built-in style, added to the document when it lacks it; undefined when it could not be */
  private async canonId(kind: CanonStyle): Promise<string | undefined> {
    const have = this.styles.find((s) => s.canon === kind)?.id
    if (have) return have
    const r = await this.client.call('docx.style', kind)
    // a shared session answers nothing when the operation could not be applied
    if (!r) return undefined
    this.styled(r)
    return r.id || undefined
  }

  /** style call answers already taken in (a shared session hands the same answer to the caller and to its adapter) */
  private taken = new WeakSet<object>()
  /** counts the looks given to styles; style id → the count when it last got one */
  private styleGen = 0
  private changedAt = new Map<string, number>()
  /** paragraph → the count its look was computed at (absent: when the document was read) */
  private lookAt = new WeakMap<Paragraph, number>()
  private passing = false
  /**
   * paragraph → the number it shares with every object it became by being converted again (same content, the look of the
   * styles by then). Not which one took the place of which: the history puts an older one back, which is converted anew,
   * and they are all the same paragraph. An edit makes an object without one.
   */
  private version = new WeakMap<Paragraph, number>()
  private versions = 0

  /** a block that took new list numbers inside (see `withMarkers`) → the block it was before the first of them */
  private renumbered = new WeakMap<Block, Block>()

  /** the block `b` is but for the list numbers inside it: `b` itself, when nothing else made it */
  unnumbered(b: Block): Block {
    return this.renumbered.get(b) ?? b
  }

  /** `now` takes the place of `was`, whose content it has */
  private converted(was: Paragraph, now: Paragraph) {
    let v = this.version.get(was)
    if (v === undefined) this.version.set(was, (v = ++this.versions))
    this.version.set(now, v)
  }

  /** whether `now` is the block `was`, as it was put in the document: nobody edited it since (converted again, at most) */
  sameNow(was: Block, now: Block): boolean {
    if (was === now) return true
    if (was.t !== 'p' || now.t !== 'p') return false
    const v = this.version.get(was)
    return v !== undefined && v === this.version.get(now)
  }

  /** takes in the answer of a style call: the picker's list and, when styles look different now, what shows them */
  styled(res: { styles: StyleInfo[]; changed?: string[]; headers?: HeaderFooters }) {
    if (this.taken.has(res)) return
    this.taken.add(res)
    this.styles = res.styles
    this.onStyles?.(res.styles)
    if (!res.changed?.length) return
    if (res.headers) this.onHeaders?.(res.headers)
    this.styleGen++
    for (const id of res.changed) this.changedAt.set(id, this.styleGen)
    this.onDirty?.()
    this.catchUp()
  }

  // ---------------------------------------------------------------- page setup

  /** the page setup changed (here or by a collaborator) */
  onPage?: (page: PageSetup, sects?: SectSetups) => void
  /** the page setup as last changed in this session (undefined: as in the file) */
  pageNow?: PageSetup
  /** the section breaks as a save would write them now (undefined: as in the file) */
  sectsNow?: SectSetups

  paged(res: PageSetResult) {
    if (this.taken.has(res)) return
    this.taken.add(res)
    this.pageNow = res.page
    this.sectsNow = res.sects
    this.onPage?.(res.page, res.sects)
    this.onDirty?.()
  }

  /** Changes the page setup of the whole document (size, orientation, margins, columns); undoable. */
  async setPage(set: PageSet): Promise<PageSetResult | undefined> {
    if (!Object.keys(set).length) return
    const res = await this.client.call('docx.page', set)
    if (!res) return
    this.paged(res)
    const sel = this.input.lastSel ?? { a: { pa: '0', o: 0 }, f: { pa: '0', o: 0 } }
    this.history.push({ pas: [], before: [], after: [], selBefore: sel, selAfter: sel, label: 'page', t: Date.now(), page: { undo: res.undo, redo: set } })
    this.future = []
    this.emitState(this.input.sel() ?? sel)
    return res
  }

  // ---------------------------------------------------------------- tracked changes

  /** edits are recorded as tracked changes ("suggesting") */
  tracking = false
  /** the name tracked changes made here are signed with */
  author: () => string = () => 'Me'

  /** the mark of a change made now: with the time of this clock too, which the copies of a room have to write alike */
  private mark(): TrackMark {
    const now = new Date()
    return { k: 'ins', author: this.author(), date: wallTime(now.getTime(), -now.getTimezoneOffset()), utc: isoOf(now.getTime()) }
  }
  onTracking?: (on: boolean) => void

  setTracking(on: boolean) {
    this.tracking = on
    this.onTracking?.(on)
    this.emitState(this.input.sel())
  }

  /** every editable paragraph, top level and in table cells, with its address */
  private allParas(): { pa: string; p: Paragraph }[] {
    const out: { pa: string; p: Paragraph }[] = []
    this.st.blocks.forEach((b, bi) => {
      if (b.t === 'p') {
        if (b.pid !== undefined && !b.ro) out.push({ pa: String(bi), p: b })
      } else if (b.t === 'tbl')
        b.rows.forEach((r, ri) =>
          r.cells.forEach((c, ci) => c.blocks.forEach((x, k) => x.t === 'p' && x.pid !== undefined && !x.ro && out.push({ pa: `${bi}.${ri}.${ci}.${k}`, p: x }))),
        )
    })
    return out
  }

  /** how many tracked changes the document holds (runs of inserted / deleted text) */
  changeCount(): number {
    return this.allParas().reduce((n, x) => n + changeSpans(x.p).length, 0)
  }

  /**
   * Accepts (or rejects) the tracked changes in the selection — the change at the caret when nothing is selected —
   * or all of them. Undoable.
   */
  review(accept: boolean, all = false): number {
    const label = accept ? 'accept' : 'reject'
    let done = 0
    if (all) return this.reviewMany(accept, this.allParas(), () => [0, Infinity], () => true)
    const sel = this.input.sel()
    if (!sel) return 0
    const [s, e] = ordered(this, sel)
    let pas = this.span(s.pa, e.pa)
    // over tables, or cells: all of the document, the cells selected, else what stands between the two ends
    if (!pas) {
      const whole = this.wholeRange(s, e)
      const cells = whole ? undefined : this.cellRange(sel)
      if (whole) return this.reviewMany(accept, this.allParas(), () => [0, Infinity], () => true)
      if (cells && cells.cells > 1) {
        const inside = new Set(cellsIn(cells.t, cells.rect).map((c) => `${cells.bi}.${c.ri}.${c.ci}`))
        const chosen = this.allParas().filter((x) => inside.has(x.pa.slice(0, x.pa.lastIndexOf('.'))))
        return this.reviewMany(accept, chosen, () => [0, Infinity], () => true)
      }
      const list = this.allParas()
      const [from, to] = [list.findIndex((x) => x.pa === s.pa), list.findIndex((x) => x.pa === e.pa)]
      if (from < 0 || to < from) return 0
      return this.reviewMany(accept, list.slice(from, to + 1), (pa) => [pa === s.pa ? s.o : 0, pa === e.pa ? e.o : Infinity], (pa) => pa !== e.pa)
    }
    // the caret at the start of a part stands on the page break before it, when that is a change: on that alone
    if (s.pa === e.pa && s.o === 0 && e.o === 0 && this.breakAt(s.pa)) {
      const prev = shiftPa(s.pa, -1)
      const next = resolveBreaks([this.para(prev)!, this.para(s.pa)!], accept)
      const at = next.length > 1 ? s : { pa: prev, o: plen(this.para(prev)!.runs as RRun[]) }
      this.replace([prev, s.pa], next, { a: at, f: at }, { label, want: true, remount: true })
      return 1
    }
    // the paragraph marks the selection goes over; the caret at one, with no change of text there: that one
    const caret = s.pa === e.pa && s.o === e.o
    const at = caret ? this.para(s.pa)! : undefined
    const onMark = !!at?.end && s.o === plen(at.runs as RRun[]) && !changeSpans(at).some((x) => !x.mark && !x.brk && x.a <= s.o && s.o <= x.b)
    if (onMark && this.para(shiftPa(s.pa, 1))) pas = [s.pa, shiftPa(s.pa, 1)]
    // every part of the paragraphs at the two ends, which a page break cuts: what is chosen in them stays what it was
    const whole = [...pas]
    const pidAt = (pa: string) => this.para(pa)?.pid
    while (pidAt(shiftPa(whole[0], -1)) === pidAt(whole[0])) whole.unshift(shiftPa(whole[0], -1))
    while (pidAt(shiftPa(whole[whole.length - 1], 1)) === pidAt(whole[whole.length - 1])) whole.push(shiftPa(whole[whole.length - 1], 1))
    const marks = whole.map((pa) => {
      const i = pas.indexOf(pa)
      return i >= 0 && !!this.para(pa)!.end && (onMark ? i === 0 : i < pas.length - 1)
    })
    const gone = whole.map((pa) => this.goesWhole(pa))
    const breaks = new Set(pas.slice(1).map((pa) => this.para(pa)!.br))
    const resolved = whole.map((pa) => {
      const p = this.para(pa)!
      const i = pas.indexOf(pa)
      if (i < 0) return p
      let a = i === 0 ? s.o : 0
      let b = i === pas.length - 1 ? e.o : plen(p.runs as RRun[])
      if (onMark) return p
      if (pas.length === 1 && a === b) {
        // caret: the change it touches
        const span = changeSpans(p).find((x) => !x.mark && x.a <= a && a <= x.b && (x.a < a || a < x.b || x.b > x.a))
        if (!span) return p
        a = span.a
        b = span.b
      }
      // (a selected mark is taken with its note's reference, which is not seen before it)
      for (const m of this.noteMarks(p)) {
        if (b > a && a === m.at + 1) a--
        if (b === m.at + 1) b--
      }
      done += changeSpans({ ...p, runs: sliceRunsOf(p, a, b) }).filter((x) => !x.brk && !x.mark).length
      return { ...p, runs: resolveRuns(p.runs, a, b, accept), edited: true }
    })
    // (the page breaks inside the selection)
    const next = resolveBreaks(resolveMarks(resolved, (i) => marks[i], accept, (a, b, r) => this.join(a, b, r as RRun[]), (i) => gone[i], this.mayGo(whole)), accept, (p) => breaks.has(p.br))
    done += marks.filter(Boolean).length + pas.slice(1).filter((pa) => this.para(pa)!.br?.tc && pidAt(shiftPa(pa, -1)) === pidAt(pa)).length
    if (!done) return 0
    this.reviewed(whole, next, s, label)
    return done
  }

  /**
   * Accepts or rejects in `chosen` (in document order): the changes of the text in `range` of each paragraph, the change
   * of its mark where `marked`. One undo step.
   */
  private reviewMany(accept: boolean, chosen: { pa: string; p: Paragraph }[], range: (pa: string) => [number, number], marked: (pa: string) => boolean): number {
    const label = accept ? 'accept' : 'reject'
    let done = 0
    // one paragraph (or one run of neighbouring top-level paragraphs) at a time
    // (a part a page break ends is taken with the one after it: the break may go)
    // (and one a paragraph mark before it may join to)
    const changed = chosen.filter((x, i) => hasChanges(x.p) || (!!chosen[i - 1]?.p.end && x.pa === shiftPa(chosen[i - 1].pa, 1)))
    // (with every part of its paragraph, one a page break cuts)
    const pids = new Set(changed.map((x) => x.p.pid))
    const hits = chosen.filter((x) => pids.has(x.p.pid))
    const groups: { pa: string; p: Paragraph }[][] = []
    for (const h of hits) {
      const g = groups[groups.length - 1]
      const last = g?.[g.length - 1]
      if (last && h.pa === shiftPa(last.pa, 1) && (!h.pa.includes('.') || h.p.pid === last.p.pid || last.p.end)) g.push(h)
      else groups.push([h])
    }
    const h0 = this.history.length
    this.batched(() => {
      // (from the end: a break that goes takes a block with it, and the addresses after it move)
      for (const g of groups.reverse()) {
        const pas = g.map((x) => x.pa)
        const gone = pas.map((pa) => this.goesWhole(pa))
        let found = 0
        const runs = g.map(({ pa, p }) => {
          const [a, b] = range(pa)
          const end = Math.min(b, plen(p.runs as RRun[]))
          found += changeSpans({ ...p, runs: sliceRunsOf(p, a, end) }).filter((x) => !x.brk && !x.mark).length + (p.end && marked(pa) ? 1 : 0) + (p.br?.tc ? 1 : 0)
          return { ...p, runs: resolveRuns(p.runs, a, end, accept), edited: true }
        })
        if (!found) continue
        done += found
        const next = resolveBreaks(resolveMarks(runs, (i) => marked(pas[i]), accept, (a, b, r) => this.join(a, b, r as RRun[]), (i) => gone[i], this.mayGo(pas)), accept)
        this.reviewed(pas, next, { pa: pas[0], o: 0 }, label)
      }
    })
    // one undo step for the whole command
    const parts = this.history.splice(Math.min(h0, this.history.length))
    if (parts.length) this.history.push(parts.length > 1 ? { ...parts[parts.length - 1], group: parts } : parts[0])
    if (done) this.emitState(this.input.sel())
    return done
  }

  /**
   * Whether an inserted paragraph mark with nothing left before it, rejected at the end of the paragraphs `pas`, takes
   * its paragraph with it: a table that takes the caret follows, and no table stands before it that would join that one.
   */
  private mayGo(pas: string[]): boolean {
    const last = pas[pas.length - 1]
    if (last.includes('.') || !this.cellPa(Number(last) + 1)) return false
    let i = Number(last)
    while (this.st.blocks[i - 1]?.t === 'p') i--
    return this.st.blocks[i - 1]?.t !== 'tbl'
  }

  /** puts what reviewing made of the paragraphs `pas` in their place, the caret at `at` */
  private reviewed(pas: string[], next: Paragraph[], at: Pos, label: 'accept' | 'reject') {
    if (next.length) return void this.replace(pas, next, { a: at, f: at }, { label, want: true, remount: true })
    // (nothing is left of them: a table stands where they were)
    const bi = Number(pas[0])
    const to = { pa: shiftPaBlock(this.cellPa(bi + pas.length)!, -pas.length), o: 0 }
    this.replaceBlocks(bi, pas.length, [], { a: to, f: to })
  }

  private goesWhole(pa: string): boolean {
    const c = this.container(pa)!
    return wholeDeleted(c.list, c.at)
  }

  /** whether the block at `pa` is a part of a paragraph after a page break that is a tracked change */
  private breakAt(pa: string): boolean {
    const p = this.para(pa)
    return !!p?.br?.tc && this.para(shiftPa(pa, -1))?.pid === p.pid
  }

  /** Selects the next (or previous) tracked change after the caret; false when there is none. */
  gotoChange(dir: 1 | -1): boolean {
    const all = this.allParas()
    const sel = this.input.sel()
    const [s, e] = sel ? ordered(this, sel) : [null, null]
    const here = (dir > 0 ? e : s) ?? { pa: dir > 0 ? '0' : String(this.st.blocks.length), o: 0 }
    // (none in a hidden row: it could not be shown)
    const spans = all.filter((x) => !this.inHidden(x.pa)).flatMap((x) => changeSpans(x.p).flatMap((c) => (c.brk && !this.breakAt(x.pa) ? [] : [{ pa: x.pa, ...c }])))
    const range = (x: { pa: string; a: number; b: number; mark?: true }): Sel => {
      const next = x.mark && this.para(shiftPa(x.pa, 1)) ? shiftPa(x.pa, 1) : undefined
      return { a: { pa: x.pa, o: x.a }, f: next ? { pa: next, o: 0 } : { pa: x.pa, o: x.b } }
    }
    const after = (x: { pa: string; a: number; b: number; brk?: true; mark?: true }) => {
      const c = this.cmp(x.pa, here.pa)
      // (not the one that is selected. A page break is no characters: the change after it starts where it does, and the
      // caret on it has it only where a step through the changes put it there)
      const selected = !!s && !!e && x.pa === s.pa && x.a === s.o && range(x).f.pa === e.pa && range(x).f.o === e.o && (!x.brk || (this.reached?.pa === x.pa && this.reached.o === x.a))
      return c !== 0 ? c * dir > 0 : !selected && (dir > 0 ? x.a >= here.o : x.b <= here.o)
    }
    const hit = dir > 0 ? spans.find(after) : [...spans].reverse().find(after)
    if (!hit) return false
    const to = range(hit)
    this.reached = to.a
    this.pendingSel = to
    this.input.lastSel = to
    this.changed()
    this.emitState(to)
    return true
  }

  /** where the last step through the changes went */
  private reached?: { pa: string; o: number }

  // ---------------------------------------------------------------- headers / footers

  /** the headers / footers changed (here or by a collaborator) */
  onHF?: (r: Omit<HFSetResult, 'undo'>) => void
  /** headers / footers as last changed in this session (undefined: as in the file) */
  hfNow?: Omit<HFSetResult, 'undo'>

  hfed(res: HFSetResult) {
    if (this.taken.has(res)) return
    this.taken.add(res)
    const { undo: _, ...now } = res
    this.hfNow = now
    this.sectsNow = now.sects
    this.onHF?.(this.hfNow)
    this.onDirty?.()
  }

  /** Changes the headers / footers (text, page numbers, different first page); undoable. */
  async setHeaderFooter(set: HFSet): Promise<HFSetResult | undefined> {
    if (!set.parts && !set.raw && set.titlePg === undefined) return
    const res = await this.client.call('docx.hf', set)
    if (!res) return
    this.hfed(res)
    const sel = this.input.lastSel ?? { a: { pa: '0', o: 0 }, f: { pa: '0', o: 0 } }
    this.history.push({ pas: [], before: [], after: [], selBefore: sel, selAfter: sel, label: 'header', t: Date.now(), hf: { undo: res.undo, redo: set } })
    this.future = []
    this.emitState(this.input.sel() ?? sel)
    return res
  }

  private rehf(set: HFSet) {
    this.client
      .call('docx.hf', set)
      .then((res) => res && this.hfed(res))
      .catch((e) => console.error('[office-engine] header / footer change failed', e))
  }

  private repage(set: PageSet) {
    this.client
      .call('docx.page', set)
      .then((res) => res && this.paged(res))
      .catch((e) => console.error('[office-engine] page setup failed', e))
  }

  private async setStyle(id: string, look: StyleLook) {
    const res = await this.client.call('docx.styleSet', id, look)
    if (res) this.styled(res)
    return res
  }

  /** undo / redo of a style's look */
  private restyle(id: string, look: StyleLook) {
    this.setStyle(id, look).catch((e) => console.error('[office-engine] style change failed', e))
  }

  /**
   * "Update style to match": the paragraph style takes the look of the selection (font, size, colour, bold, italic,
   * underline, strikethrough; alignment, line and paragraph spacing), the selected paragraphs get the style, and
   * every paragraph of the style follows. Written to this document's styles only.
   * `target`: a style id, or `@kind` for a built-in style the document may not have yet.
   * Resolves to whether the style looks different now (undefined: there was nothing to take a look from).
   */
  async updateStyle(target: string): Promise<boolean | undefined> {
    const sel = this.input.sel()
    const r = sel && this.selectedParas(sel)
    const c = r && this.container(r.s.pa)
    const src = r && this.para(r.s.pa)
    if (!sel || !r || !c || !src) return
    const picked = this.commandParas(sel)!.map((pa) => this.para(pa)!)
    const id = target.startsWith('@') ? await this.canonId(target.slice(1) as CanonStyle) : target
    if (!id) return
    // the look as the styles give it outside any table: what a table style adds belongs to the table
    const parts = this.partsOf(c.list, src.pid!, c.at)
    const conv = await this.client.call('docx.convert', [paraSpec(parts)], true)
    const bare = (conv?.[0] ?? []).filter((b): b is Paragraph => b.t === 'p')[parts.indexOf(src)]
    if (!bare || plen(bare.runs as RRun[]) !== plen(src.runs as RRun[])) return
    // the first character selected (the one before the caret when nothing is)
    const o = collapsed(sel) ? r.s.o : r.s.o + (plen(src.runs as RRun[]) > r.s.o ? 1 : 0)
    const run = runAt(bare.runs as RRun[], o) as (Inline & { t: 'text' }) | undefined
    const look: StyleLook = { ...paraLook(bare.ps), ...(run ? { ...runLook(run.s), font: firstFont(run.s.font) } : { sz: bare.markSz, font: firstFont(bare.markFont) }) }
    const res = await this.setStyle(id, look)
    // no answer: a shared session could not apply it
    if (!res || res.missing) return
    const style = res.changed.length ? { id, undo: res.undo, redo: look } : undefined
    // the paragraphs picked, where they are now; edited meanwhile, they stay as they are and the style keeps its look
    const where = () => {
      // (each by itself: those of a command on the whole document are not neighbours)
      const places = this.places()
      const used = new Set<string>()
      const pas: string[] = []
      for (const was of picked) {
        const at = places.get(was.pid!)?.find((l) => !used.has(l.pa) && this.sameNow(was, l.list[l.index]))?.pa
        if (at === undefined || !this.para(at)) return null
        used.add(at)
        pas.push(at)
      }
      return pas.length ? pas : null
    }
    const alone = () => {
      if (!style) return false
      this.history.push({ pas: [], before: [], after: [], selBefore: sel, selAfter: sel, label: 'style', t: Date.now(), style })
      this.future = []
      this.emitState(this.input.sel())
      return true
    }
    const here = where()
    if (!here) return alone()
    // nothing to do to them: they have the style, and it already looked like them
    if (!style && picked.every((p) => p.sid === id)) return false
    const cur = here.map((pa) => this.para(pa)!)
    // They get the style. What their text sets itself and the style gives now is dropped, so that the next look given
    // to the style reaches this text too; kept where dropping it would show (it overrides a table or character style).
    const ref = runLook((runAt(src.runs as RRun[], o) as (Inline & { t: 'text' }) | undefined)?.s)
    const refP = paraLook(src.ps)
    const plain = cur.map((p): Paragraph => ({ ...p, pd: restyled(p, id), sid: id, edited: true }))
    const tidy = plain.map((p): Paragraph => {
      const pd: ParaDirty = { ...p.pd }
      const own = paraLook(p.ps)
      for (const k of PARA_LOOK) if (look[k] !== undefined && own[k] === refP[k]) pd[k] = null
      const runs = p.runs.map((x) => {
        if (x.t !== 'text' || !run) return x
        const mine = runLook(x.s)
        const d: RunSet = { ...(x.d ?? {}) }
        for (const k of RUN_LOOK) if (mine[k] === ref[k]) d[k] = null
        return { ...x, d }
      })
      return { ...p, pd, runs }
    })
    const tried = await this.client.call('docx.convert', [...plain, ...tidy].map((p) => paraSpec([p])))
    const pas = where()
    if (!pas) return alone()
    const first = (i: number) => (tried?.[i] ?? []).find((b): b is Paragraph => b.t === 'p')
    const next = plain.map((p, i) => {
      const a = first(i)
      const b = first(i + plain.length)
      if (!a || !b) return p
      const la = charLooks(a)
      const lb = charLooks(b)
      let at = 0
      const runs = p.runs.map((x, j) => {
        const from = at
        at += rlen(x as RRun)
        for (let k = from; k < at; k++) if (la[k] !== lb[k]) return x
        return tidy[i].runs[j]
      })
      const pd = JSON.stringify(paraLook(a.ps)) === JSON.stringify(paraLook(b.ps)) ? tidy[i].pd : p.pd
      return { ...p, pd, runs: normalize(runs as RRun[]) as Inline[] }
    })
    this.replace(pas, next, this.input.sel() ?? sel, { label: 'style', want: true })
    if (style) this.history[this.history.length - 1].style = style
    return !!style
  }

  /** a paragraph whose style got another look after its own look was computed */
  private behind(p: Paragraph, normal: string): boolean {
    const at = this.changedAt.get(p.sid || normal)
    return at !== undefined && (this.lookAt.get(p) ?? 0) < at
  }

  /** every paragraph with an id, in document order (those of table cells too), the parts a page break splits it in together */
  private groups(): { pa: string; parts: Paragraph[] }[] {
    const out: { pa: string; parts: Paragraph[] }[] = []
    const scan = (list: Block[], pa: (i: number) => string) => {
      let last: Paragraph | undefined
      list.forEach((b, i) => {
        if (b.t !== 'p' || b.pid === undefined) return void (last = undefined)
        if (last && last.pid === b.pid) out[out.length - 1].parts.push(b)
        else out.push({ pa: pa(i), parts: [b] })
        last = b
      })
    }
    scan(this.st.blocks, String)
    this.st.blocks.forEach((b, bi) => {
      if (b.t === 'tbl') b.rows.forEach((row, ri) => row.cells.forEach((cell, ci) => scan(cell.blocks, (i) => `${bi}.${ri}.${ci}.${i}`)))
    })
    return out
  }

  /** shows the paragraphs whose style got another look with it (those a collaborator sends may still have the old one) */
  private catchUp() {
    if (!this.changedAt.size || this.passing) return
    this.passing = true
    this.pass().catch((e) => console.error('[office-engine] restyle failed', e))
  }

  /** converts the paragraphs behind their style again, a slice at a time, and gives them the look that comes back */
  private async pass() {
    try {
      const tries = new Map<number, number>()
      let since = performance.now()
      for (;;) {
        // with the engine on this thread the rounds follow each other without a pause: typing and painting get through
        if (performance.now() - since > 40) {
          await new Promise((r) => setTimeout(r, 0))
          since = performance.now()
        }
        const gen = this.styleGen
        const normal = this.styles.find((s) => s.canon === 'normal')?.id ?? ''
        const batch = this.groups()
          .filter((g) => g.parts.some((p) => this.behind(p, normal)) && (tries.get(g.parts[0].pid!) ?? 0) < 3)
          .slice(0, 200)
        if (!batch.length) return
        const res = await this.client.call('docx.convert', batch.map((g) => paraSpec(g.parts)))
        // never rebuild paragraphs under an active IME composition
        await this.composedAll()
        // a style changed again meanwhile: what came back may be the look before that
        if (gen !== this.styleGen) {
          tries.clear()
          continue
        }
        const where = new Map(this.groups().map((g) => [g.parts[0], g]))
        const sel = this.input.readSel()
        let touched = false
        let caret = false
        for (const [gi, g] of batch.entries()) {
          const pid = g.parts[0].pid!
          const cur = where.get(g.parts[0])
          if (!cur || cur.parts.length !== g.parts.length || cur.parts.some((p, i) => p !== g.parts[i])) {
            // edited meanwhile (other objects now): converted in a later round, or with its next edit when it keeps changing
            const n = (tries.get(pid) ?? 0) + 1
            tries.set(pid, n)
            if (n >= 3) this.stale.add(pid)
            continue
          }
          const conv = (res?.[gi] ?? []).filter((b): b is Paragraph => b.t === 'p')
          const next = conv.length === g.parts.length ? g.parts.map((p, i) => reskin(p, conv[i])) : []
          if (!next.length || next.some((p) => !p)) {
            // not the same content when converted alone: it takes the look with its next conversion
            for (const p of g.parts) this.lookAt.set(p, gen)
            this.stale.add(pid)
            continue
          }
          next.forEach((p, i) => {
            const pa = shiftPa(cur.pa, i)
            this.put(pa, p!)
            this.lookAt.set(p!, gen)
            this.converted(g.parts[i], p!)
            caret ||= sel?.a.pa === pa || sel?.f.pa === pa
          })
          // text typed into an empty paragraph starts from the formatting kept for it: converted with that edit
          if (g.parts.some((p) => p.caret)) this.stale.add(pid)
          touched = true
        }
        if (!touched) continue
        // the caret inside a rebuilt paragraph is put back after the render
        if (caret && sel && !this.pendingSel) this.pendingSel = sel
        this.changed()
        this.emitState(this.input.sel())
      }
    } finally {
      // on the way out, before anything else runs: a style changing right then starts a pass of its own
      this.passing = false
    }
  }

  // ---------------------------------------------------------------- images

  /** selects the inline object at (pa, o) */
  selectObject(pa: string, o: number) {
    const sel = { a: { pa, o }, f: { pa, o: o + 1 } }
    this.moveTo(sel)
    this.onSelection(sel)
  }

  private imageSel(): Sel | null {
    const sel = this.input.sel()
    const img = sel && this.state(sel)?.img
    return img ? { a: { pa: img.pa, o: img.o }, f: { pa: img.pa, o: img.o + 1 } } : null
  }

  private patchImage(fn: (x: Inline & { t: 'img' }) => Inline) {
    const sel = this.imageSel()
    if (!sel) return
    if (!this.patchObjects(sel, (x) => (x.t === 'img' ? fn(x) : x))) return
    this.pendingSel = sel
    this.pendingNoRefocus = this.input.formatting
  }

  /** told why a command of the selected picture does nothing (see `Inline` `img` `held`) */
  onRefused?: (why: 'group' | 'canvas' | 'vmlGroup') => void

  /** whether a picture's `what` cannot be written into the file; said where so */
  refused(x: { held?: 'group' | 'canvas' | 'vmlGroup' }, what: 'size' | 'original' | 'alt' | 'replace'): boolean {
    // (the size of one of its pictures is not that of a group)
    const no = x.held === 'vmlGroup' || (x.held === 'canvas' && what !== 'alt') || (x.held === 'group' && (what === 'replace' || what === 'original'))
    if (no) this.onRefused?.(x.held!)
    return no
  }

  /** the selected picture, where its `what` can be written */
  private writable(what: 'size' | 'original' | 'alt' | 'replace'): boolean {
    const at = this.imageSel()?.a
    const p = at && this.para(at.pa)
    const x = p && (splitRuns(p.runs as RRun[], at.o)[1][0] as Inline | undefined)
    return x?.t !== 'img' || !this.refused(x, what)
  }

  moveImage(x: number, y: number) {
    if (!Number.isFinite(x) || !Number.isFinite(y) || !this.writable('size')) return
    this.patchImage((img) => img.fl && !img.fl.behind && img.fl.wrap === 'none'
      ? { ...img, moved: true, fl: { ...img.fl, hRel: 'page', vRel: 'page', x, y, hAlign: undefined, vAlign: undefined } }
      : img)
  }

  /** exact size in pt */
  setImageSize(w: number, h: number) {
    if (!this.writable('size')) return
    this.patchImage((x) => ({ ...x, w: +Math.max(4, w).toFixed(1), h: +Math.max(4, h).toFixed(1), resized: true }))
  }

  /** the picture's size on paper, in px → pt, fitted to the text area */
  imageOriginal(nw: number, nh: number) {
    const sel = this.imageSel()
    if (!sel || !this.writable('original')) return
    // (on its side, it is its height that the text's width holds)
    const [s] = ordered(this, sel)
    const x = this.para(s.pa) && (splitRuns(this.para(s.pa)!.runs as RRun[], s.o)[1][0] as Inline | undefined)
    const side = x?.t === 'img' && Math.abs((x.look?.rot ?? 0) % 180) > 45 && Math.abs((x.look?.rot ?? 0) % 180) < 135
    const { w, h } = this.fitted(side ? { w: nh, h: nw } : { w: nw, h: nh }, s.pa)
    this.setImageSize(side ? h : w, side ? w : h)
  }

  setAltText(alt: string) {
    if (!this.writable('alt')) return
    this.patchImage((x) => ({ ...x, alt: alt || undefined, altSet: true }))
  }

  async replaceImage(file: Blob) {
    const sel = this.imageSel()
    if (!sel || !this.writable('replace')) return
    const refused: string[] = []
    const added = await this.addPicture(file, refused)
    if (!added) return this.refusedPictures(refused)
    const { rid, path: target, dims } = added
    this.input.restore(sel)
    this.patchImage(({ crop: _, ...x }) => {
      // keep the current width, follow the new picture's proportions (its cut was the old picture's)
      // (as wide as before; narrower where that would make it taller than the page's text)
      const h = x.w * (dims.h / Math.max(1, dims.w))
      const k = Math.min(1, this.heightAt(path(sel.a.pa)[0]) / Math.max(1, turnedSize(x.w, h, x.look?.rot).h))
      return { ...x, target, rid, repl: !!x.src, w: +(x.w * k).toFixed(1), h: +(h * k).toFixed(1), resized: true }
    })
  }

  /** deletes the selection (or the selected object) */
  deleteSelection() {
    const sel = this.input.sel()
    if (sel && !collapsed(sel)) opInsert(this, sel, '')
  }

  insertText(text: string) {
    const sel = this.input.sel()
    if (sel) opInsert(this, sel, text)
  }

  /**
   * Puts `text` in place of [a, b) of a paragraph (Find and Replace), a step of its own for Undo. What is marked as
   * deleted in there is no part of what is replaced: it stays, after the new text. Returns where the new text ends;
   * undefined: nothing was done.
   */
  replaceText(pa: string, a: number, b: number, text: string): Pos | undefined {
    const p = this.para(pa)
    if (!p) return
    const was = this.pendSel
    this.pendSel = null
    this.putText(p, pa, a, b, text)
    // (set by the edit: the caret it leaves is behind the new text, also behind what is struck out while suggesting)
    const end = (this.pendSel as Sel | null)?.f
    this.pendSel ??= was
    return end
  }

  /** Replace All: each of the matches, given in reading order, is replaced, all in one step of Undo */
  replaceAll(matches: { pa: string; a: number; b: number }[], text: string) {
    // (from the last on, so that the places of the others stay)
    this.together(() => {
      for (let i = matches.length - 1; i >= 0; i--) this.replaceText(matches[i].pa, matches[i].a, matches[i].b, text)
    })
    this.emitState(this.input.sel())
  }

  private putText(p: Paragraph, pa: string, a: number, b: number, text: string) {
    const sel = { a: { pa, o: a }, f: { pa, o: b } }
    // (the edit is made here, wherever the caret is: what a tracked change takes in is told by that, and Undo selects it)
    this.input.lastSel = sel
    const runs = p.runs as RRun[]
    const gone = sliceRuns(runs, a, b).filter((r) => (r as Inline).tc?.k === 'del')
    // (suggesting: nothing of it goes, and the new text is put beside it)
    if (!gone.length || this.tracking) return opInsert(this, sel, text, { apart: true })
    const rest = normalize([...splitRuns(runs, a)[0], ...staying(runs, a, b, (r) => (r as Inline).tc?.k === 'del'), ...splitRuns(runs, b)[1]])
    const at = { pa, o: a + text.length }
    this.replace([pa], [this.withRuns(p, insertText(rest, a, text, undefined, this.defaultRun(p), linkOver(runs, a, b), lookOver(this, sel), standsAt(splitRuns(runs, a)[1][0])))], { a: at, f: at }, { label: 'type', apart: true, keep: [a, plen(runs) - b], want: true })
  }

  // ---------------------------------------------------------------- paint format

  /** copies the caret's character formatting; the next selection receives it */
  copyFormat() {
    if (this.painter) {
      this.painter = null
      this.onPainter?.(false)
      return
    }
    this.painter = this.formatHere()
    if (this.painter) this.onPainter?.(true)
  }

  /** the format copied with the keyboard: given as often as asked, until another one is copied */
  private copied: RunSet | null = null

  copyKeyFormat() {
    this.copied = this.formatHere() ?? this.copied
  }

  pasteKeyFormat() {
    const sel = this.input.sel()
    const set = this.copied ?? this.painter
    if (set && sel && !collapsed(sel)) this.paint(set)
  }

  private formatHere(): RunSet | null {
    // (of a selection, what its first character has)
    const sel = this.input.sel()
    const s = sel && ordered(this, sel)[0]
    const st = this.state(s && !collapsed(sel) ? { a: s, f: { ...s, o: s.o + 1 } } : sel)
    if (!st) return null
    return {
      b: st.b,
      i: st.i,
      u: st.u ? 'single' : 'none',
      strike: st.strike,
      // what the text has none of is painted as none: the target's style does not bring it back
      color: st.color ?? 'auto',
      hl: st.hl ?? 'none',
      va: st.va ?? 'baseline',
      sz: st.sz,
      font: st.font ? (/^\s*"?([^",]+)/.exec(st.font)?.[1] ?? st.font) : undefined,
    } as RunSet
  }

  /** applies the copied formatting to the current selection (after the mouse is released) */
  applyPainter(): boolean {
    const set = this.painter
    const sel = this.input.readSel()
    if (!set || !sel || collapsed(sel)) return false
    this.painter = null
    this.onPainter?.(false)
    this.paint(set)
    return true
  }

  private paint(set: RunSet) {
    const s: Partial<RunStyle> = {}
    for (const [k, v] of Object.entries(set)) {
      if (k === 'font') (s as Record<string, unknown>).font = v ? cssFont(v as string) : undefined
      else if (k === 'u') (s as Record<string, unknown>).u = v
      else (s as Record<string, unknown>)[k] = v === null || v === 'auto' || v === 'none' || v === 'baseline' ? undefined : v
      if (k === 'hl' && v === 'none') s.shd = undefined
    }
    // a link keeps its own look: what the text copied has none of is not written as none on it, only its own setting goes
    const onLink = (run: RRun, d: object) =>
      linkOf(run) ? Object.fromEntries(Object.entries(d).map(([k, v]) => [k, v === 'auto' || v === 'none' && k === 'hl' || v === 'baseline' ? null : v])) : d
    this.format(s, set, { fit: onLink })
  }

  // ---------------------------------------------------------------- toolbar state

  /**
   * The marks that all of the text selected has: the buttons shown pressed, and what the next press takes off (a
   * selection that has a mark in part gets it whole, as in Word). Null: no text is selected, or not text alone (a
   * table between, which no format goes across).
   */
  private sharedMarks(sel: Sel): Marks | null {
    const [s, e] = ordered(this, sel)
    const whole = this.wholeRange(s, e)
    const [a, b] = [this.container(s.pa), this.container(e.pa)]
    if (!whole && (!a || a.list !== b?.list)) return null
    // (a mark no run has voted on is not there; va: its value may be undefined)
    const all: Partial<Marks> = {}
    let text = false
    const marks = (): Marks | null => (text ? { b: false, i: false, u: false, strike: false, va: undefined, ...all } : null)
    // (read for each selection, a long one too: no list of its paragraphs is made, and it ends where nothing is shared)
    const paras = whole && this.parasIn(...whole)
    const [first, last] = paras ? [0, paras.length - 1] : [a!.at, b!.at]
    for (let i = first; i <= last; i++) {
      const p = paras ? this.para(paras[i]) : a!.list[i]
      if (p?.t !== 'p' || p.pid === undefined || p.ro) return null
      const [from, to] = [i > first ? 0 : s.o, i < last ? Infinity : e.o]
      let o = 0
      for (const x of p.runs) {
        const at = o
        o += rlen(x as RRun)
        // (a picture takes no format, see `untaken`; a run does not vote on what it does not take, nor when it shows no glyph)
        const not = untaken(x as RRun)
        if (!not || o <= from || at >= to) continue
        text = true
        if (!showsText(x as RRun)) continue
        const m = marksOf(wholeLook((x as { s: RunStyle }).s))
        for (const k of ['b', 'i', 'u', 'strike'] as const) if (!not.includes(k)) all[k] = (all[k] ?? true) && m[k]
        if (!not.includes('va')) all.va = !('va' in all) || all.va === m.va ? m.va : undefined
        if (all.b === false && all.i === false && all.u === false && all.strike === false && 'va' in all && !all.va) return marks()
      }
    }
    return marks()
  }

  state(sel = this.input.sel(), { pendingList = false } = {}): FormatState | null {
    if (!sel) return null
    sel = this.input.placed(sel)
    const [s] = ordered(this, sel)
    const p = this.para(s.pa)
    if (!p) return null
    const first = this.lead(s.pa)!
    const run = runAt(p.runs as RRun[], collapsed(sel) ? s.o : s.o + (plen(p.runs as RRun[]) > s.o ? 1 : 0)) as (Inline & { t: 'text' }) | undefined
    // (beside a link: the look of what is typed there, while the link next to the caret is the one the link dialog changes)
    const look = collapsed(sel) ? ((lookTyped(this, s) ?? (p.caret && this.defaultRun(p))) as typeof run) : run
    const rs = wholeLook({ ...(look?.s ?? {}), ...(collapsed(sel) ? this.pend?.s ?? {} : {}) })
    const [, e] = ordered(this, sel)
    let img: FormatState['img']
    if (s.pa === e.pa && e.o === s.o + 1) {
      const [, right] = splitRuns(p.runs as RRun[], s.o)
      const x = right[0] as Inline | undefined
      // (the picture tools are for a picture the document holds)
      if (x?.t === 'img' && x.away === undefined && !x.hidden) img = { w: x.w, h: x.h, alt: x.alt, target: x.target, pa: s.pa, o: s.o, ...(x.held ? { held: x.held } : {}), ...(x.look?.rot && !x.group ? { rot: x.look.rot } : {}) }
    }
    return {
      before: p.ps.before ?? 0,
      after: p.ps.after ?? 0,
      line: (p.pd?.lineRule ? undefined : p.pd?.line) ?? (p.ps.lineRule === 'auto' || !p.ps.lineRule ? p.ps.line : undefined),
      link: (run as { href?: string } | undefined)?.href,
      inTable: s.pa.includes('.'),
      cells: this.cellState(sel),
      tracking: this.tracking,
      inChange: (() => {
        const [, e2] = ordered(this, sel)
        // (a page break is met by the caret on it: a selection that starts after it does not hold it)
        const caret = s.pa === e2.pa && s.o === e2.o
        return changeSpans(p).some((x) => (x.brk ? caret && s.o === 0 && this.breakAt(s.pa) : s.pa === e2.pa ? x.a <= e2.o && s.o <= x.b : true))
      })(),
      img,
      ...((!collapsed(sel) && this.sharedMarks(sel)) || marksOf(rs)),
      color: rs.color,
      hl: rs.hl ?? rs.shd,
      sz: rs.sz ?? p.markSz ?? this.defaultSz,
      font: rs.font ?? p.markFont ?? this.defaultFont,
      align: p.ps.align ?? (p.ps.bidi ? 'right' : 'left'),
      style: p.sid,
      lst: pendingList ? listOf(first) : first.lst,
      canUndo: this.canUndo,
      canRedo: this.canRedo,
    }
  }

  private cellState(sel: Sel): FormatState['cells'] {
    const r = this.cellRange(sel)
    if (!r) return undefined
    const [bi, ri, ci] = path(sel.f.pa)
    const cell = (this.st.blocks[bi] as Table).rows[ri]?.cells[ci]
    return { n: r.cells, merged: !!cell && (cell.colSpan > 1 || cell.rowSpan > 1), shd: cell?.shd, vAlign: cell?.vAlign ?? 'top' }
  }

  private emitState(sel: Sel | null) {
    if (this.batch) return
    const st = sel ? this.state(sel) : null
    this.onState?.(st)
    for (const fn of this.stateSubs) fn(st)
    this.onImage?.(st?.img ?? null)
    this.onHistory?.(this.canUndo, this.canRedo)
  }

  onSelection(sel: Sel | null) {
    if (sel && this.pend && !this.input.composingAt(this.pend.at) && (sel.a.pa !== this.pend.at.pa || sel.a.o !== this.pend.at.o)) this.pend = null
    this.markCells(sel)
    this.emitState(sel)
  }

  /** table cells covered by a selection that spans more than one cell get a tint */
  private markCells(sel: Sel | null) {
    const root = this.input.root
    if (!root) return
    root.querySelectorAll('.de-cell-sel').forEach((el) => el.classList.remove('de-cell-sel'))
    const r = sel ? this.cellRange(sel) : null
    if (!r || r.cells < 2) return
    // (a cell of a row cut by a page is shown in two parts)
    for (const c of cellsIn(r.t, r.rect)) for (const p of root.querySelectorAll(`[data-pa^="${r.bi}.${c.ri}.${c.ci}."]`)) p.closest('td')?.classList.add('de-cell-sel')
  }
}

/** the paragraphs of these blocks, those of tables one after the other */
const textBlocks = (blocks: Block[]): Block[] => blocks.flatMap((b) => (b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.flatMap((c) => textBlocks(c.blocks))) : b.t === 'p' ? [b] : []))

/** whether two paragraphs are formatted alike as paragraphs */
const alikeLook = (a: Paragraph, b: Paragraph) => a.sid === b.sid && (a.from ?? a.pid) === (b.from ?? b.pid) && JSON.stringify(a.pd ?? {}) === JSON.stringify(b.pd ?? {})

/** a file as a data: URL */
const dataAddress = (file: Blob) =>
  new Promise<string>((resolve, reject) => {
    const read = new FileReader()
    read.onload = () => resolve(read.result as string)
    read.onerror = () => reject(read.error)
    read.readAsDataURL(file)
  })

/** the table of a paste that is one table of several cells, and nothing else but its caption (a single cell is text) */
function cellsOnly(items: PastedPara[]): PastedPara | undefined {
  const [item, ...more] = items.filter((p) => p.table || (!p.caption && p.runs.some((r) => r.t !== 'text' || r.text.trim())))
  return item?.table && !more.length && item.table.flat().length > 1 ? item : undefined
}

type RichParaLike = Parameters<NonNullable<Parameters<typeof opInsertRuns>[4]>[number]>[0]

/** what the pictures of one copy may take together as `data:` addresses: their characters, and the pixels drawn for them (at the key press, about 50 ms a million) */
const MAX_COPIED = { chars: 16_000_000, pixels: 1 << 24 }

/**
 * The bytes of a picture shown, as an address another document can read: a `data:` URL, within `room`. `frame`: it is
 * turned or mirrored by its frame, which is drawn into the pixels (with its cut), as they are seen.
 */
function pictureAddress(img: HTMLImageElement | undefined, own: string, room: { chars: number; pixels: number }, frame?: Extract<Inline, { t: 'img' }>): string | undefined {
  let url = img?.src
  if (!img || !url) return undefined
  if (frame || !url.startsWith('data:')) {
    const { naturalWidth: w, naturalHeight: h } = img
    if (!w || !h) return undefined
    const [l, t, r, b] = frame?.crop ?? [0, 0, 0, 0]
    const [sw, sh] = [w * Math.max(0.01, 1 - l - r), h * Math.max(0.01, 1 - t - b)]
    // (the frame in the picture's own pixels: its proportion, not the bitmap's)
    const fh = frame ? (sw * frame.h) / Math.max(1, frame.w) : sh
    const rot = frame?.look?.rot ?? 0
    const size = turnedSize(sw, fh, rot)
    const [cw, ch] = [Math.max(1, Math.round(size.w)), Math.max(1, Math.round(size.h))]
    if (cw * ch > room.pixels) return undefined
    room.pixels -= cw * ch
    const canvas = document.createElement('canvas')
    canvas.width = cw
    canvas.height = ch
    try {
      const g = canvas.getContext('2d')!
      g.translate(cw / 2, ch / 2)
      g.rotate((rot * Math.PI) / 180)
      g.scale(frame?.look?.flipH ? -1 : 1, frame?.look?.flipV ? -1 : 1)
      g.drawImage(img, l * w, t * h, sw, sh, -sw / 2, -fh / 2, sw, fh)
      // (the corners a turn that is no quarter leaves empty stay see-through)
      url = canvas.toDataURL(/\.jpe?g$/i.test(own.split('"')[1] ?? '') && rot % 90 === 0 ? 'image/jpeg' : 'image/png')
    } catch {
      return undefined
    }
  }
  if (url.length > room.chars) return undefined
  room.chars -= url.length
  return url
}

/** the bytes of a data: URL as a Blob of its type; null when it is not a picture or cannot be read */
function dataBlob(url: string): Blob | null {
  const m = /^data:(image\/[\w+.-]+)((?:;[\w=.-]+)*),([\s\S]*)$/i.exec(url)
  if (!m) return null
  try {
    const bytes = /;base64/i.test(m[2]) ? Uint8Array.from(atob(m[3].replace(/\s/g, '')), (c) => c.charCodeAt(0)) : new TextEncoder().encode(decodeURIComponent(m[3]))
    return new Blob([bytes], { type: m[1].toLowerCase() })
  } catch {
    return null
  }
}

function imageSize(blob: Blob): Promise<{ w: number; h: number }> {
  return new Promise((resolve) => {
    const url = URL.createObjectURL(blob)
    const img = new Image()
    img.onload = () => {
      resolve({ w: img.naturalWidth || 300, h: img.naturalHeight || 200 })
      URL.revokeObjectURL(url)
    }
    img.onerror = () => {
      resolve({ w: 300, h: 200 })
      URL.revokeObjectURL(url)
    }
    img.src = url
  })
}
