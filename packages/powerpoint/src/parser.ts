import { officeHex } from 'bm-office-core/graphics/color'
import type { DocComment } from 'bm-office-core/ooxml/comments'
import { readPptxComments, PptxComments, staleAnchors, writePptxComments } from './comments'
import { fitToText, shrinkText, type TextSize } from './fit'
import { keepParas, rawItems, readItems } from 'bm-office-core/drawingml/paras'
import { isSymbolFont } from 'bm-office-core/graphics/symbol'
import { diagramBudget, DiagramParts, DRAWN_NS, drawnSize } from 'bm-office-core/drawingml/diagram'
import { dropThumbnail, relIdsIn, relPrefixes } from 'bm-office-core/archive/relationships'
import { DELETED_PART, dropDeleted, readDeleted, takeFallbacks, writeDeleted, type Deleted } from './prune'
import { OpcPackage, relOfType, relsOfType, type Rels } from 'bm-office-core/archive/opc'
import { parseTheme, type Theme } from 'bm-office-core/graphics/theme'
import { emuToPx } from 'bm-office-core/graphics/units'
import { attrValue, decodeXml, kid, kids, num, path, type XEl, SLIDE_UNDERSTOOD } from 'bm-office-core/xml/parser'
import { chartTheme } from 'bm-office-core/charts/chart-theme'
import { chartKeys, pointBudget, readSavedChart, showable, type ChartModel, type PointBudget } from 'bm-office-core/charts/chart'
import type { Box, PParaSpec, PresentationMeta, PRunSet, SlideEl, SlideModel } from 'bm-office-core/drawingml/types'
import { clone, el, escText, getAttr, isNode, kidOf, kidsOf, local, parseRaw, prefixOf, removeKids, rootEl, serialize, setAttr, setOrdered, takenBranch, walkOoxml, type RChild, type RNode } from 'bm-office-core/xml/raw'
import { dict } from 'bm-office-core/utils/dict'
import { safeHref } from 'bm-office-core/utils/url'
import { REL_NS } from 'bm-office-core/ooxml/package'

import { type GenPara, FILLS, type Part, type Master, type Layout, itemText, colorUnder, titleOf, indexPlaceholders, identity, SlideRenderer } from 'bm-office-core/drawingml/renderer'
export const PPTX_MIME = 'application/vnd.openxmlformats-officedocument.presentationml.presentation'

const RPR_KIDS = ['ln', 'noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill', 'effectLst', 'effectDag', 'highlight', 'uLnTx', 'uLn', 'uFillTx', 'uFill', 'latin', 'ea', 'cs', 'sym', 'hlinkClick', 'hlinkMouseOver', 'rtl', 'extLst']
const ALGN_OUT: Record<string, string> = dict({ left: 'l', center: 'ctr', right: 'r', justify: 'just' })

function findShape(nodes: RChild[], sid: number): RNode | undefined {
  let found: RNode | undefined
  for (const n of nodes) {
    if (!isNode(n)) continue
    walkOoxml(n, (c) => {
      if (found) return true
      if (local(c.q) !== 'sp') return
      const nv = kidOf(c, 'nvSpPr')
      const id = getAttr(kidOf(nv, 'cNvPr') ?? c, 'id')
      if (id !== undefined && Number(id) === sid) found = c
      return true
    })
  }
  return found
}

/** `findShape` of every id at once: of two shapes with one id the first */
function shapesById(nodes: RChild[]): Map<number, RNode> {
  const out = new Map<number, RNode>()
  for (const n of nodes) {
    if (!isNode(n)) continue
    walkOoxml(n, (c) => {
      if (local(c.q) !== 'sp') return
      const id = getAttr(kidOf(kidOf(c, 'nvSpPr'), 'cNvPr') ?? c, 'id')
      if (id !== undefined && !out.has(Number(id))) out.set(Number(id), c)
      return true
    })
  }
  return out
}

/** the `a:tc` at [row, col] of the table in graphic frame `sid` */
export function findCell(nodes: RChild[], sid: number, cell: [number, number]): RNode | undefined {
  let frame: RNode | undefined
  for (const n of nodes) {
    if (!isNode(n)) continue
    walkOoxml(n, (c) => {
      if (frame) return true
      if (local(c.q) !== 'graphicFrame') return
      const id = getAttr(kidOf(kidOf(c, 'nvGraphicFramePr'), 'cNvPr') ?? c, 'id')
      if (id !== undefined && Number(id) === sid) frame = c
      return true
    })
  }
  let tbl: RNode | undefined
  if (frame) walkOoxml(frame, (c) => {
    if (tbl) return true
    if (local(c.q) === 'tbl') tbl = c
    return !!tbl
  })
  return tbl ? kidsOf(kidsOf(tbl, 'tr')[cell[0]], 'tc')[cell[1]] : undefined
}

/** key of a text target (a shape, or a table cell of a graphic frame) */
const tkey = (path: string, sid: number, cell?: [number, number]) => `${path}#${sid}${cell ? `:${cell[0]}.${cell[1]}` : ''}`

/** the items of a paragraph (see `rawItems`): what a run reference counts */
const runsOf = (para: RNode | undefined) => (para ? rawItems(para) : [])

/** an item with properties of its own for a text edit to build on; a field and an equation are written back whole */
const isRun = (c: RNode) => ['r', 'br'].includes(local(c.q))

/** an element as its XML (none: the empty string): two that say the same are the same string */
const sigOf = (n: RNode | undefined) => (n ? serialize(n) : '')

/** what tells a run from another for a text edit to build on: its properties (a field or an equation: all of it) */
const runSig = (c: RNode) => (isRun(c) ? `R${sigOf(kidOf(c, 'rPr'))}` : `F${serialize(c)}`)

/** the run properties of a run that has none of its own, in a paragraph that ends with `end` (prefix `A`) */
const endRPr = (end: RNode | undefined, A: string): RNode => (end ? { ...clone(end), q: A + 'rPr' } : el(A + 'rPr', { lang: 'en-US', dirty: '0' }))

/** a paragraph given as XML (by a collaborator): one `a:p` holding properties, runs, line breaks, fields and equations, and nothing else */
function paraNode(xml: string): RNode {
  const nodes = parseRaw(xml).filter((n) => isNode(n) || n.trim())
  const n = nodes[0]
  if (nodes.length !== 1 || !isNode(n) || local(n.q) !== 'p') throw new Error('Not a paragraph')
  for (const c of n.c) if (!isNode(c) ? c.trim() : !inParagraph(c)) throw new Error('Not a paragraph')
  return n
}

/** what `paraNode` takes in a paragraph: what the reader reads in one */
function inParagraph(c: RNode): boolean {
  const l = local(c.q)
  if (['pPr', 'r', 'br', 'fld', 'endParaRPr'].includes(l)) return true
  // an equation: `a14:m` holding Office Math
  if (l === 'm') return c.c.every((x) => !isNode(x) || ['oMath', 'oMathPara'].includes(local(x.q)))
  if (l !== 'AlternateContent') return false
  const held = takenBranch(c, SLIDE_UNDERSTOOD)?.c.filter(isNode)
  return !!held && held.every((x) => (local(x.q) === 'm' ? inParagraph(x) : !['p', 'pPr', 'endParaRPr'].includes(local(x.q))))
}

/** what of `a:rPr` is not formatting: the language and proofing marks, a link, the font of a symbol's character, the direction */
const NOT_LOOKS = new Set(['lang', 'altLang', 'noProof', 'dirty', 'err', 'smtClean', 'smtId', 'bmk'])
const NOT_LOOK_KIDS = new Set(['hlinkClick', 'hlinkMouseOver', 'sym', 'rtl'])

export function applyPRunSet(rPr: RNode, set: PRunSet, A: string) {
  if (set.clear) {
    for (const [, name] of [...rPr.a.matchAll(/([\w.:-]+)\s*=\s*(?:"[^"]*"|'[^']*')/g)]) if (!NOT_LOOKS.has(name) && !name.startsWith('xmlns')) setAttr(rPr, name, undefined)
    const symbol = kidOf(rPr, 'latin')
    const keep = symbol && isSymbolFont(getAttr(symbol, 'typeface')) ? symbol : undefined
    rPr.c = rPr.c.filter((c) => !isNode(c) || c === keep || NOT_LOOK_KIDS.has(local(c.q)))
    rPr.self = rPr.c.length === 0
  }
  if (set.link !== undefined) {
    removeKids(rPr, (l) => l === 'hlinkClick' || l === 'hlinkMouseOver')
    rPr.self = rPr.c.length === 0
  }
  // (the address goes with the paragraph, and each copy that writes it gives it the relationship: see `linkRels`)
  if (set.link) setOrdered(rPr, el(A + 'hlinkClick', { 'xmlns:r': REL_NS, 'r:id': '', [LINK_TO]: set.link }), 'hlinkClick', RPR_KIDS)
  if (set.sz !== undefined) setAttr(rPr, 'sz', String(Math.round(set.sz * 100)))
  if (set.b !== undefined) setAttr(rPr, 'b', set.b ? '1' : '0')
  if (set.i !== undefined) setAttr(rPr, 'i', set.i ? '1' : '0')
  if (set.u !== undefined) setAttr(rPr, 'u', set.u ? 'sng' : 'none')
  if (set.strike !== undefined) setAttr(rPr, 'strike', set.strike ? 'sngStrike' : 'noStrike')
  if ('color' in set) {
    removeKids(rPr, (l) => FILLS.has(l))
    const color = officeHex(set.color)
    if (color) setOrdered(rPr, el(A + 'solidFill', {}, [el(A + 'srgbClr', { val: color })]), 'solidFill', RPR_KIDS)
  }
  if (set.font) setOrdered(rPr, el(A + 'latin', { typeface: set.font }), 'latin', RPR_KIDS)
  const hl = officeHex(set.hl)
  if ('hl' in set) setOrdered(rPr, hl ? el(A + 'highlight', {}, [el(A + 'srgbClr', { val: hl })]) : undefined, 'highlight', RPR_KIDS)
  if ('baseline' in set) setAttr(rPr, 'baseline', set.baseline ? String(Math.round(set.baseline * 1000)) : undefined)
}

/** where a link that has no relationship yet goes (`PRunSet.link`): in paragraphs on their way to a slide only */
const LINK_TO = 'oeLink'

const PPR_KIDS = ['lnSpc', 'spcBef', 'spcAft', 'buClrTx', 'buClr', 'buSzTx', 'buSzPct', 'buSzPts', 'buFontTx', 'buFont', 'buNone', 'buAutoNum', 'buChar', 'buBlip', 'tabLst', 'defRPr', 'extLst']
const BULLETS = new Set(['buNone', 'buAutoNum', 'buChar', 'buBlip'])

/** how far a level is from the next (EMU), and the largest margin the schema takes */
const LEVEL_STEP = 457200
const MAX_MARL = 51206400

/** paragraph-level changes made in the editor */
export function applyPPr(ppr: RNode, spec: PParaSpec, A: string) {
  if (spec.algn) setAttr(ppr, 'algn', ALGN_OUT[spec.algn])
  const was = Number(getAttr(ppr, 'lvl') ?? 0)
  if (spec.lvl !== undefined && spec.lvl !== was) {
    setAttr(ppr, 'lvl', spec.lvl ? String(spec.lvl) : undefined)
    // margins of the paragraph's own move with the level (the hanging indent stays): without them, the level's apply
    const marL = getAttr(ppr, 'marL')
    if (marL !== undefined) setAttr(ppr, 'marL', String(Math.min(MAX_MARL, Math.max(0, Number(marL) + (spec.lvl - was) * LEVEL_STEP))))
  }
  if (spec.bullet) {
    const lvl = Number(getAttr(ppr, 'lvl') ?? 0)
    removeKids(ppr, (l) => BULLETS.has(l))
    if (spec.bullet === 'none') {
      setOrdered(ppr, el(A + 'buNone'), 'buNone', PPR_KIDS)
      // no hanging indent, the inherited one neither: all lines start at the level's place
      setAttr(ppr, 'marL', String(lvl * LEVEL_STEP))
      setAttr(ppr, 'indent', '0')
    } else {
      const node = spec.bullet === 'bullet' ? el(A + 'buChar', { char: '•' }) : el(A + 'buAutoNum', { type: 'arabicPeriod' })
      // the list's own font, for numbers the theme's: the font of the symbol before (on the paragraph, or inherited)
      // would draw the numbers as symbols
      removeKids(ppr, (l) => l === 'buFontTx')
      setOrdered(ppr, el(A + 'buFont', { typeface: spec.bullet === 'bullet' ? 'Arial' : '+mj-lt' }), 'buFont', PPR_KIDS)
      setOrdered(ppr, node, spec.bullet === 'bullet' ? 'buChar' : 'buAutoNum', PPR_KIDS)
      // (no margin of its own, or the one a list switched off leaves)
      const marL = getAttr(ppr, 'marL')
      if (!marL || (getAttr(ppr, 'indent') === '0' && Number(marL) === lvl * LEVEL_STEP)) {
        setAttr(ppr, 'marL', String(342900 + lvl * LEVEL_STEP))
        setAttr(ppr, 'indent', '-342900')
      }
    }
  }
  if (spec.lnPct) setOrdered(ppr, el(A + 'lnSpc', {}, [el(A + 'spcPct', { val: String(Math.round(spec.lnPct * 100000)) })]), 'lnSpc', PPR_KIDS)
  ppr.self = ppr.c.length === 0
}

/** what a part was (null: absent) before and after an edit: the text of an XML part, the bytes of any other (a picture, an embedded workbook) */
export interface PartPatch {
  path: string
  before: string | Uint8Array | null
  after: string | Uint8Array | null
}

/**
 * One undoable edit. A shape edit is the slide XML before / after (`path`); a slide list edit (add, delete, move, hide…)
 * is the patches of every part it touched, the comments it removed, and the slide to show after undo / redo.
 */
export interface UndoEntry {
  path: string
  before: string
  after: string
  parts?: PartPatch[]
  gone?: DocComment[]
  focus?: [number, number]
  /** a slide delete: its note (see `prune.ts`) */
  slideNote?: string
  /** a text edit: the text it is of (slide, shape, cell), so that typing going on in it stays one step */
  text?: string
  /** a text edit: what tells the runs of the slide's edited texts from those of the file, before and after it */
  gen?: [before: GenSnap, after: GenSnap]
  /** a text edit: which entry of its text made it (see `forgetText`) */
  of?: number
}

/** the run maps of the edited texts of one slide (see `genMaps`) */
export type GenSnap = [key: string, map: GenPara[]][]

/** a name that only counts the slide ("Slide 3", "page1", "Page-2"): it says nothing its place does not */
const COUNTED_NAME = /^(slide|page)[ _-]?\d+$/i

/**
 * What the list of slides says of a slide part: whether it is hidden from the show (`show="0"` on its root), and the
 * name it gives itself (`p:cSld name`: a page's name in a drawing)
 */
export async function slideHead(pkg: OpcPackage, path: string): Promise<{ hidden: boolean; name?: string }> {
  // both open the part: its first bytes are read, not the whole slide (every slide is asked when a deck opens)
  const reader = (await pkg.stream(path)).getReader()
  const chunks: Uint8Array[] = []
  let n = 0
  try {
    while (n < 4096) {
      const { done, value } = await reader.read()
      if (done) break
      chunks.push(value)
      n += value.length
    }
  } finally {
    void reader.cancel().catch(() => {})
  }
  const head = new Uint8Array(n)
  let at = 0
  for (const c of chunks) {
    head.set(c, at)
    at += c.length
  }
  const xml = decodeXml(head.subarray(0, 4096))
  const hidden = /<[\w:]*sld\b[^>]*\sshow="(?:0|false)"/.test(xml)
  const said = /<(?:\w+:)?cSld\b[^>]*?\sname=(?:"([^"]*)"|'([^']*)')/.exec(xml)
  const name = attrValue(said?.[1] ?? said?.[2] ?? '').trim()
  return name && !COUNTED_NAME.test(name) ? { hidden, name } : { hidden }
}

export class PptxPresentation {
  private masters = new Map<string, Promise<Master>>()
  /** the comments (read in `open`) */
  comments = new PptxComments()
  private layouts = new Map<string, Promise<Layout>>()
  /** charts by part, read once however many slides show them */
  private charts = new Map<string, Promise<ChartModel | null>>()
  /** the points the presentation's charts may still read together: one read past them keeps its placeholder */
  private chartPoints = pointBudget()
  private chartKey = chartKeys()
  /** the points of the charts each slide shows: the slides together have a budget of them (a chart on a master is on every slide) */
  private shownPoints = new Map<number, PointBudget>()
  private available = pointBudget()
  private tableStyles?: Promise<Map<string, XEl>>
  readonly meta: PresentationMeta

  private constructor(
    readonly pkg: OpcPackage,
    readonly mainPath: string,
    private defaultTextStyle: XEl | undefined,
    meta: PresentationMeta,
  ) {
    this.meta = meta
  }

  static async open(pkg: OpcPackage, mainPath: string): Promise<PptxPresentation> {
    const root = await pkg.xml(mainPath)
    if (!root) throw new Error('Missing presentation part')
    const rels = await pkg.rels(mainPath)
    const sz = kid(root, 'sldSz')
    const nsz = kid(root, 'notesSz')
    const slides: PresentationMeta['slides'] = []
    for (const s of kids(kid(root, 'sldIdLst'), 'sldId')) {
      const rel = rels.get(s.a['r:id'])
      if (rel && pkg.has(rel.target)) slides.push({ index: slides.length, path: rel.target, hidden: false })
    }
    // hidden slides say so on their own root: a show leaves them out, the list dims them. A named one says it there too
    await Promise.all(slides.map(async (s) => void Object.assign(s, await slideHead(pkg, s.path))))
    const meta: PresentationMeta = {
      w: emuToPx(num(sz?.a.cx, 9144000)),
      h: emuToPx(num(sz?.a.cy, 6858000)),
      ...(num(nsz?.a.cx) && num(nsz?.a.cy) ? { notesW: emuToPx(num(nsz!.a.cx)), notesH: emuToPx(num(nsz!.a.cy)) } : {}),
      count: slides.length,
      firstNumber: num(root.a.firstSlideNum, 1)!,
      slides,
    }
    const pres = new PptxPresentation(pkg, mainPath, kid(root, 'defaultTextStyle'), meta)
    // (the deck opens without it; `downloadCopy`, which must not miss a deletion, reads it and fails)
    pres.deleted = await readDeleted(pkg).catch((e: Error) => {
      console.warn('[office-engine] the note of deletions not read:', e.message)
      return new Map()
    })
    pres.comments = await readPptxComments(pkg, rels, slides, meta).catch((e: Error) => {
      console.warn('[office-engine] comments not read:', e.message)
      return new PptxComments()
    })
    return pres
  }

  private async part(p: string): Promise<Part> {
    const root = await this.pkg.slideXml(p)
    if (!root) throw new Error(`Missing part ${p}`)
    const spTree = path(root, 'cSld', 'spTree')
    const rels = await this.pkg.rels(p)
    return { path: p, root, rels, vml: await this.vmlPictures(rels), spTree, ...indexPlaceholders(spTree) }
  }

  /**
   * An embedded object (a worksheet, a chart of Microsoft Graph, a slide) names the shape of the part's legacy
   * drawing that shows it (`spid`); PowerPoint 2007 files have its picture nowhere else, and newer ones keep the
   * picture of their own in an mc:Fallback, which is what is read (see `SLIDE_UNDERSTOOD`). The shapes' pictures, by shape id.
   */
  private async vmlPictures(rels: Rels): Promise<Map<string, string> | undefined> {
    let out: Map<string, string> | undefined
    for (const rel of relsOfType(rels, 'vmlDrawing')) {
      if (rel.external || !this.pkg.has(rel.target)) continue
      const [vml, vrels] = await Promise.all([this.pkg.xml(rel.target), this.pkg.rels(rel.target)])
      const walk = (el: XEl | undefined) => {
        if (!el) return
        const img = el.n === 'shape' ? kid(el, 'imagedata') : undefined
        // (o:relid, read without its prefix; r:id in what other writers make)
        const target = img ? vrels.get(img.a.relid ?? img.a['r:id'] ?? '') : undefined
        // a named shape keeps the id objects point at in o:spid
        if (target && !target.external) for (const id of [el.a.spid, el.a.id]) if (id) (out ??= new Map()).set(id, target.target)
        for (const c of el.c) walk(c)
      }
      walk(vml)
    }
    return out
  }

  private master(p: string): Promise<Master> {
    let m = this.masters.get(p)
    if (!m) {
      m = (async () => {
        const part = await this.part(p)
        const themeRel = relOfType(part.rels, 'theme')
        const theme = parseTheme(themeRel ? await this.pkg.xml(themeRel.target) : undefined)
        const themeRels = themeRel ? await this.pkg.rels(themeRel.target) : new Map()
        const clrMap = { ...(kid(part.root, 'clrMap')?.a ?? {}) }
        const tx = kid(part.root, 'txStyles')
        return { ...part, theme, themeRels, clrMap, title: kid(tx, 'titleStyle'), body: kid(tx, 'bodyStyle'), other: kid(tx, 'otherStyle') }
      })()
      this.masters.set(p, m)
    }
    return m
  }

  private layout(p: string): Promise<Layout> {
    let l = this.layouts.get(p)
    if (!l) {
      l = (async () => {
        const part = await this.part(p)
        const mRel = relOfType(part.rels, 'slideMaster')
        if (!mRel) throw new Error(`Layout ${p} has no master`)
        const master = await this.master(mRel.target)
        return { ...part, master, clrMap: clrMapOf(part.root, master.clrMap) }
      })()
      this.layouts.set(p, l)
    }
    return l
  }

  private getTableStyles(): Promise<Map<string, XEl>> {
    if (!this.tableStyles) {
      this.tableStyles = (async () => {
        const map = new Map<string, XEl>()
        const rel = relOfType(await this.pkg.rels(this.mainPath), 'tableStyles')
        const root = rel ? await this.pkg.xml(rel.target) : undefined
        for (const s of kids(root, 'tblStyle')) map.set(s.a.styleId, s)
        return map
      })()
    }
    return this.tableStyles
  }

  /**
   * Whether the shape or picture `top` of slide `index` takes the color of its line from the file, its own or what it
   * inherits. Asked of the file, hidden or not, not of what is painted: it decides what an operation writes, which
   * every copy of a room must decide alike.
   */
  async lineColored(index: number, top: number): Promise<boolean> {
    const info = this.meta.slides[index]
    return !!info && (await this.renderer(index, await this.part(info.path), new Date())).lineColored(top)
  }

  private async renderer(index: number, slide: Part, now: Date): Promise<SlideRenderer> {
    const lRel = relOfType(slide.rels, 'slideLayout')
    const layout = lRel ? await this.layout(lRel.target) : undefined
    const master = layout?.master
    const theme = master?.theme ?? parseTheme(undefined)
    const clrMap = clrMapOf(slide.root, layout?.clrMap ?? master?.clrMap ?? {})
    return new SlideRenderer(this, slide, layout, master, theme, clrMap, index, await this.getTableStyles(), now)
  }

  /** of the groups `groups` of slide `path`, those written inside `mc:AlternateContent`, which are not taken apart */
  private async wrappedIn(path: string, groups: Record<number, Box>): Promise<{ wrapped?: number[] }> {
    const xml = await this.pkg.text(path)
    if (!xml.includes('AlternateContent')) return {}
    const nodes = parseRaw(xml)
    const tree = kidOf(kidOf(rootEl(nodes), 'cSld'), 'spTree')
    const out = new Set<number>()
    for (const c of tree?.c ?? []) {
      if (!isNode(c) || local(c.q) !== 'AlternateContent') continue
      walkOoxml(c, (n) => {
        const id = local(n.q) === 'cNvPr' ? Number(getAttr(n, 'id')) : NaN
        if (groups[id]) out.add(id)
        return false
      })
    }
    return out.size ? { wrapped: [...out] } : {}
  }

  /** a slide as it is shown at `now` (what its automatic dates say) */
  async slide(index: number, now = new Date()): Promise<SlideModel> {
    const info = this.meta.slides[index]
    if (!info) throw new Error(`No slide #${index}`)
    const slide = await this.part(info.path)
    const r = await this.renderer(index, slide, now)
    const { layout, master, theme } = r
    const els: SlideEl[] = []
    const showSlideMaster = slide.root.a.showMasterSp !== '0'
    if (master && showSlideMaster && layout?.root.a.showMasterSp !== '0') r.walk(master, master.spTree, identity, els, true)
    if (layout && showSlideMaster) r.walk(layout, layout.spTree, identity, els, true)
    r.walk(slide, slide.spTree, identity, els, false)
    // charts take the place of their frames' placeholders where their parts can be read, and while the slides' charts
    // together are within their budget of points
    const models: (ChartModel | null)[] = []
    for (const c of r.charts) models.push(await this.chart(c.target, theme, r.clrMap))
    const bg = r.background()
    const under = colorUnder(bg)
    // Replacements preserve positions. Only index frames if there are repeated lookups.
    const positions = r.charts.length + r.diagrams.length > 1 ? new Map<SlideEl, number>() : undefined
    if (positions) els.forEach((el, i) => positions.set(el, i))
    const locate = (el: SlideEl) => positions ? positions.get(el) ?? -1 : els.indexOf(el)
    await this.drawDiagrams(r, els, locate)
    // Compute and commit synchronously after the last await so concurrent slides cannot spend the same points.
    const previous = this.shownPoints.get(index)
    const left = this.available.left + (previous?.left ?? 0)
    const spare = this.available.spare + (previous?.spare ?? 0)
    const room = { left, spare }
    r.charts.forEach((c, k) => {
      const i = locate(c.el)
      const model = models[k]
      const shown = i >= 0 && model ? showable(room, model) : undefined
      // (a chart's labels are colored by what shows through it: a copy per background, with a picture of its own)
      if (shown) els[i] = { t: 'chart', box: c.el.box, model: under ? { ...shown, under, key: `${shown.key} ${under}` } : shown, ...(c.el.top !== undefined ? { top: c.el.top } : {}), ...(c.el.action ? { action: c.el.action } : {}), ...(c.el.alt ? { alt: c.el.alt } : {}) }
    })
    this.available = room
    if (left !== room.left || spare !== room.spare) this.shownPoints.set(index, { left: left - room.left, spare: spare - room.spare })
    else if (previous) this.shownPoints.delete(index)
    return {
      index,
      number: this.meta.firstNumber + index,
      w: this.meta.w,
      h: this.meta.h,
      bg,
      els,
      ...(Object.keys(r.groups).length ? { groups: r.groups, ...(await this.wrappedIn(info.path, r.groups)) } : {}),
      ...(r.frames.length ? { frames: r.frames } : {}),
      hidden: slide.root.a.show === '0' || slide.root.a.show === 'false',
      // (a hidden title is not drawn, and still names its slide: authors hide one for the outline's sake)
      title: r.title ?? (titleOf(slide.spTree, now) || undefined),
      notes: await this.notesOf(slide.rels, now),
    }
  }

  /**
   * Diagrams take the place of their frames' placeholders where their saved drawings can be read, while those of the
   * slide are within their budget (many frames may show one large drawing).
   */
  private async drawDiagrams(r: SlideRenderer, els: SlideEl[], locate: (el: SlideEl) => number): Promise<void> {
    if (!r.diagrams.length) return
    const parts = new DiagramParts(this.pkg)
    const sized = new Map<Part, Promise<Map<number, RNode>>>()
    const budget = diagramBudget(5000, 16 << 20)
    for (const d of r.diagrams) {
      const i = locate(d.el)
      if (i < 0) continue
      const shown = await parts.place(budget, d.part.rels, d.data, d.colors)
      if (!shown) continue
      const found = shown.drawing
      let frames = sized.get(d.part)
      if (!frames) sized.set(d.part, (frames = this.sizedFrames(d.part.path)))
      const frame = d.id !== undefined ? (await frames).get(d.id) : undefined
      const at = frame && drawnSize(frame, found)
      const inner = r.diagram(found, shown.colors)
      if (!inner.length) continue
      const { box, top, action, alt } = d.el
      els[i] = { t: 'diagram', box, w: at ? emuToPx(at.cx) : d.w, h: at ? emuToPx(at.cy) : d.h, els: inner, ...(top !== undefined ? { top } : {}), ...(action ? { action } : {}), ...(alt ? { alt } : {}) }
    }
  }

  /** the graphic frames of a part by their ids, when any of them notes what size its diagram was drawn for */
  private async sizedFrames(part: string): Promise<Map<number, RNode>> {
    const out = new Map<number, RNode>()
    const xml = await this.pkg.text(part)
    if (!xml.includes(DRAWN_NS)) return out
    for (const n of parseRaw(xml)) {
      if (!isNode(n)) continue
      walkOoxml(n, (c) => {
        if (local(c.q) !== 'graphicFrame') return
        const id = getAttr(kidOf(kidOf(c, 'nvGraphicFramePr'), 'cNvPr') ?? c, 'id')
        if (id !== undefined && !out.has(Number(id))) out.set(Number(id), c)
        return true
      })
    }
    return out
  }

  /** a chart in the colors of the slide that shows it: read once per color map */
  private chart(target: string, theme: Theme, clrMap: Record<string, string>): Promise<ChartModel | null> {
    const as = `${target} ${Object.entries(clrMap).sort().join(' ')}`
    let c = this.charts.get(as)
    if (!c) {
      c = (async () => {
        const model = this.pkg.has(target)
          ? await readSavedChart(await this.pkg.xml(target), { theme: await chartTheme(this.pkg, target, theme), clrMap, clear: true, budget: this.chartPoints })
          : null
        return model && { ...model, key: this.chartKey(as) }
      })().catch((e: Error) => {
        console.warn('[office-engine] chart not read:', e.message)
        return null
      })
      this.charts.set(as, c)
    }
    return c
  }

  /** every slide's title placeholder text ('' where there is none): its XML only, nothing laid out */
  async titles(now = new Date()): Promise<string[]> {
    const out: string[] = []
    for (const s of this.meta.slides) out.push(titleOf((await this.part(s.path)).spTree, now))
    return out
  }

  /** speaker notes: the text of the body placeholder of the slide's notes slide (paragraphs on lines) */
  private async notesOf(slideRels: Rels, now: Date): Promise<string | undefined> {
    const rel = relOfType(slideRels, 'notesSlide')
    const root = rel ? await this.pkg.slideXml(rel.target) : undefined
    for (const sp of kids(path(root, 'cSld', 'spTree'), 'sp')) {
      if (path(sp, 'nvSpPr', 'nvPr', 'ph')?.a.type !== 'body') continue
      const lines = kids(kid(sp, 'txBody'), 'p').map((p) => readItems(p).map((c) => itemText(c, now)).join(''))
      const text = lines.join('\n')
      return text.trim() ? text : undefined
    }
    return undefined
  }
  get defaults() {
    return this.defaultTextStyle
  }

  // ---------------------------------------------------------------- editing

  private genMaps = new Map<string, GenPara[]>()
  /** of the pictures put in that have an SVG version: the raster's media part → the SVG's (see `addImagePart`) */
  svgOf = new Map<string, string>()
  /** what was deleted from the slides: what a save drops with the shapes (see `prune.ts`) */
  deleted: Deleted = new Map()
  /** the saves are files a collaboration joins from (see `compact`): they keep what was deleted */
  keepDeleted = false
  /** structural edits (shapes, slides) */
  touched = false
  /** edits of a slide (its XML before / after: shapes, text) and of the slide list, for undo */
  undoStack: UndoEntry[] = []
  redoStack: UndoEntry[] = []
  /** how many times a text began steps of its own (see `setText`: `step`); the steps it made then say which time */
  private textRun = 0
  private originals = new Map<string, string>()
  private lateShapes = new Map<string, string>()
  /** the paragraphs a kept template (`lateShapes`) had before any were added to it (see `intern`) */
  private tplBase = new Map<string, number>()

  /**
   * Takes the slide XML that text edits use as template (their run references point into it).
   * Done lazily on the first text edit; collaboration takes it up front. The templates are this copy's own: what an
   * edit shares is the paragraphs it gives (`textXml`), which every copy writes whatever its templates are.
   */
  async keepOriginal(path: string) {
    if (!this.originals.has(path)) this.originals.set(path, await this.pkg.text(path))
  }

  /**
   * Forgets what was kept of the texts of slides that are gone (their templates, their run maps): a slide added later
   * may take the part name of one that was deleted, and its texts are not those.
   */
  pruneText() {
    const there = new Set(this.meta.slides.map((s) => s.path))
    for (const p of [...this.originals.keys()]) if (!there.has(p)) this.originals.delete(p)
    for (const m of [this.lateShapes, this.tplBase, this.genMaps] as Map<string, unknown>[]) {
      for (const k of [...m.keys()]) if (!there.has(k.slice(0, k.lastIndexOf('#')))) m.delete(k)
    }
  }

  /**
   * What `shape` of slide `path` (parsed: `nodes`) holds was changed: an `mc:Fallback` around it would go on showing it
   * as it was, to a reader that takes that one. It goes, and a save drops what only it used.
   */
  /** see `SlideRenderer.placeOf` */
  async placeOf(index: number, id: number): Promise<Box | undefined> {
    const info = this.meta.slides[index]
    return info && (await this.renderer(index, await this.part(info.path), new Date())).placeOf(id)
  }

  async dropFallback(path: string, nodes: RChild[], shape: RNode): Promise<void> {
    const gone = takeFallbacks(rootEl(nodes)!, shape)
    if (!gone.length) return
    const prefixes = relPrefixes(serialize(nodes))
    const rels = await this.pkg.rels(path)
    for (const n of gone) {
      for (const id of relIdsIn(n, prefixes)) {
        const r = rels.get(id)
        if (r) this.note(path, `@${id} ${r.target}`)
      }
    }
  }

  /** notes something of slide `path` that a save drops when nothing on the slide names it (see `prune.ts`) */
  note(path: string, key: string) {
    let noted = this.deleted.get(path)
    if (!noted) this.deleted.set(path, (noted = new Set()))
    noted.add(key)
  }

  /** parts were written anew under names that may have been others': what was read of those is forgotten */
  forgetParts(paths: Iterable<string>) {
    for (const p of paths) this.charts.delete(p)
  }

  genMap(path: string, sid: number, cell?: [number, number]): GenPara[] | undefined {
    return this.genMaps.get(tkey(path, sid, cell))
  }

  /** the run maps of a slide's edited texts, as they are now */
  genSnap(path: string): GenSnap {
    return [...this.genMaps].filter(([k]) => k.startsWith(path + '#'))
  }

  /** puts back the run maps of a slide (undo / redo of a text edit: they go with the slide's XML) */
  genRestore(path: string, snap: GenSnap) {
    for (const k of [...this.genMaps.keys()]) if (k.startsWith(path + '#')) this.genMaps.delete(k)
    for (const [k, v] of snap) this.genMaps.set(k, v)
  }

  get dirty() {
    return this.genMaps.size > 0 || this.touched || this.comments.dirty
  }

  /**
   * The template of text `key` (a shape, or a table cell): what the run references of an edit point into. The shape
   * as the slide had it when its first edit came (`originals`), or a copy kept by key: a shape added after that is its
   * own template, and so is a template that was given paragraphs of its own (see `intern`).
   */
  private template(p: string, sid: number, cell?: [number, number]): RNode | undefined {
    const late = this.lateShapes.get(tkey(p, sid, cell))
    if (late) return parseRaw(late)[0] as RNode
    // (a copy: what is taken for a template may be written to)
    const held = this.syncing?.path === p ? this.syncing : undefined
    const nodes = held ? held.nodes : parseRaw(this.originals.get(p)!)
    let found: RNode | undefined
    if (held) {
      // (each asked for once among many: looked up, not searched for)
      const key = tkey(p, sid, cell)
      if (!held.found.has(key)) held.found.set(key, cell ? findCell(nodes, sid, cell) : (held.shapes ??= shapesById(nodes)).get(sid))
      found = held.found.get(key)
      return found && clone(found)
    }
    return cell ? findCell(nodes, sid, cell) : findShape(nodes, sid)
  }

  /** the slide as it was opened, read once while the texts of many of its shapes are gone through */
  private syncing?: { path: string; nodes: RChild[]; found: Map<string, RNode | undefined>; shapes?: Map<number, RNode> }

  /**
   * The paragraphs `paras` say, built from the template `orig` of text `key`: the properties of a paragraph are those
   * of the template paragraph `k` (left out: the last one the template had first), those of a run are those of the
   * template run `src`, with what the edit sets on top. A paragraph that says what one of the text's (`shape`) says is
   * that one, as it is (see `keepParas`). `map`: the reference each paragraph and run was built from.
   */
  private buildParas(key: string, orig: RNode, shape: RNode, paras: PParaSpec[]): { nodes: RNode[]; map: GenPara[] } {
    const origBody = kidOf(orig, 'txBody')
    const origParas = kidsOf(origBody, 'p')
    const A = prefixOf((kidOf(origBody, 'bodyPr') ?? origParas[0])?.q ?? 'a:x') || 'a:'
    const last = origParas[(this.tplBase.get(key) ?? origParas.length) - 1]
    const origRuns = origParas.map(runsOf)
    const map: GenPara[] = []
    const nodes: RNode[] = paras.map((spec) => {
      const tpl = spec.k !== undefined ? origParas[spec.k] : last
      const node = el(A + 'p')
      const tplPPr = kidOf(tpl, 'pPr')
      const wants = spec.algn || spec.lvl !== undefined || spec.bullet || spec.lnPct
      const ppr = tplPPr ? clone(tplPPr) : wants ? el(A + 'pPr') : undefined
      if (ppr && wants) applyPPr(ppr, spec, A)
      if (ppr) node.c.push(ppr)
      const end = kidOf(tpl, 'endParaRPr')
      const gp: GenPara = { k: spec.k, runs: [] }
      // (a run that has no properties of its own gets none; text with no run to build on, those of the paragraph's end)
      const baseRPr = (src?: [number, number]) => {
        const r = src ? origRuns[src[0]]?.[src[1]] : undefined
        const own = r ? kidOf(r, 'rPr') : endRPr(end, A)
        return own ? clone(own) : undefined
      }
      // (a run without properties gets none when what is set leaves nothing to say, as clearing does)
      const withSet = (own: RNode | undefined, set: PRunSet) => {
        const rPr = own ?? el(A + 'rPr')
        applyPRunSet(rPr, set, A)
        return own || rPr.c.length || rPr.a.trim() ? rPr : undefined
      }
      for (const run of spec.runs) {
        if (run.fld && run.src) {
          const f = origRuns[run.src[0]]?.[run.src[1]]
          if (f) {
            const field = clone(f)
            // (an equation is written back as it was)
            if (run.set && local(field.q) === 'fld') {
              const own = kidOf(field, 'rPr')
              const rPr = withSet(own, run.set)
              if (rPr && !own) field.c.unshift(rPr)
              field.self = false
            }
            node.c.push(field)
            gp.runs.push(run.src)
          }
          continue
        }
        const pieces = run.text.split(/\r\n?|[\n\v]/)
        pieces.forEach((piece, i) => {
          let rPr = baseRPr(run.src)
          if (run.set) rPr = withSet(rPr, run.set)
          if (i > 0) {
            node.c.push(el(A + 'br', {}, rPr ? [clone(rPr)] : []))
            gp.runs.push(run.src)
          }
          if (piece) {
            node.c.push(el(A + 'r', {}, [...(rPr ? [rPr] : []), el(A + 't', {}, [escText(piece)])]))
            gp.runs.push(run.src)
          }
        })
      }
      // (a paragraph that had none gets none; a new text, the usual one. One left without text keeps the look of what it had)
      if (spec.end && !gp.runs.length) {
        const rPr = baseRPr(spec.end.src) ?? el(A + 'rPr', { lang: 'en-US', dirty: '0' })
        if (spec.end.set) applyPRunSet(rPr, spec.end.set, A)
        removeKids(rPr, (l) => l === 'hlinkClick' || l === 'hlinkMouseOver')
        rPr.self = rPr.c.length === 0
        node.c.push({ ...rPr, q: A + 'endParaRPr' })
      } else if (end) node.c.push(clone(end))
      else if (!tpl) node.c.push(el(A + 'endParaRPr', { lang: 'en-US', dirty: '0' }))
      node.self = false
      map.push(gp)
      return node
    })
    const at = (i: number) => (paras[i].k !== undefined ? origParas[paras[i].k!] : undefined)
    return { nodes: keepParas(kidsOf(kidOf(shape, 'txBody'), 'p'), nodes, at), map }
  }

  /**
   * The run map of text `key` as its paragraphs are now (`shape`: the shape or cell in the slide): for each
   * paragraph the template paragraph that has its properties, for each run the template run that has its
   * properties. An edit made from the model (`k`, `src`) then builds on the text as it is: a word made bold stays
   * bold when the text is typed in again. What the template does not hold (a run that was given a format, a
   * paragraph a collaborator wrote) is added to it, in paragraphs after its own: a template only grows, so a reference
   * taken from an older model keeps its meaning. `hint`: the references the paragraphs were built from, kept where
   * they still say what the text has. Returns whether the map is the one a text has without any (each run its own).
   */
  private intern(p: string, sid: number, cell: [number, number] | undefined, shape: RNode, hint?: GenPara[]): boolean {
    const key = tkey(p, sid, cell)
    const tpl = this.template(p, sid, cell)
    const cur = kidsOf(kidOf(shape, 'txBody'), 'p')
    if (!tpl) {
      // (a shape the slide did not have when its template was taken: it is its own, as it is now)
      this.lateShapes.set(key, serialize([shape]))
      this.tplBase.set(key, cur.length)
      this.genMaps.delete(key)
      return true
    }
    let body = kidOf(tpl, 'txBody')
    const tplParas = kidsOf(body, 'p')
    const A = prefixOf((kidOf(body, 'bodyPr') ?? tplParas[0] ?? cur[0])?.q ?? 'a:x') || 'a:'
    const tplRuns = tplParas.map(runsOf)
    const paraSig = (n: RNode) => `${sigOf(kidOf(n, 'pPr'))}\u0000${sigOf(kidOf(n, 'endParaRPr'))}`
    const byPara = new Map<string, number>()
    tplParas.forEach((n, i) => byPara.has(paraSig(n)) || byPara.set(paraSig(n), i))
    const byRun = new Map<string, [number, number]>()
    tplRuns.forEach((rs, i) => rs.forEach((c, j) => byRun.has(runSig(c)) || byRun.set(runSig(c), [i, j])))
    const holds = (src: [number, number] | undefined, sig: string) => !!src && !!tplRuns[src[0]]?.[src[1]] && runSig(tplRuns[src[0]][src[1]]) === sig
    const added: RNode[] = []
    const map: GenPara[] = cur.map((para, pi) => {
      const ps = paraSig(para)
      const hk = hint?.[pi]?.k
      let k = hk !== undefined && tplParas[hk] && paraSig(tplParas[hk]) === ps ? hk : tplParas[pi] && paraSig(tplParas[pi]) === ps ? pi : byPara.get(ps)
      // what this paragraph has that the template lacks: one paragraph more in the template, with its properties
      let more: RNode | undefined
      const grow = () => {
        if (!more) {
          const pPr = kidOf(para, 'pPr')
          const end = kidOf(para, 'endParaRPr')
          more = { q: para.q, a: para.a, self: false, c: [...(pPr ? [clone(pPr)] : []), ...(end ? [clone(end)] : [])] }
          added.push(more)
        }
        return tplParas.length + added.indexOf(more)
      }
      if (k === undefined) {
        k = grow()
        byPara.set(ps, k)
      }
      const fromEnd = sigOf(endRPr(kidOf(para, 'endParaRPr'), A))
      const runs = runsOf(para).map((c, j): [number, number] | undefined => {
        const sig = runSig(c)
        const h = hint?.[pi]?.runs[j]
        if (holds(h, sig)) return h
        const rPr = isRun(c) ? kidOf(c, 'rPr') : undefined
        // a run that says nothing of its own: the one in its place when that one says nothing either, else none
        if (isRun(c) && !rPr) return tplRuns[pi]?.[j] && !kidOf(tplRuns[pi][j], 'rPr') && isRun(tplRuns[pi][j]) ? [pi, j] : undefined
        if (holds([pi, j], sig)) return [pi, j]
        // a run that says what the end of its paragraph does: no run to build on
        if (rPr && sigOf(rPr) === fromEnd) return undefined
        const known = byRun.get(sig)
        if (known) return known
        const at = grow()
        const kept = clone(c)
        const end = more!.c.length && local((more!.c[more!.c.length - 1] as RNode).q) === 'endParaRPr' ? more!.c.length - 1 : more!.c.length
        more!.c.splice(end, 0, kept)
        const src: [number, number] = [at, runsOf(more!).indexOf(kept)]
        byRun.set(sig, src)
        return src
      })
      return { k, runs }
    })
    if (added.length) {
      if (!this.tplBase.has(key)) this.tplBase.set(key, tplParas.length)
      if (!body) {
        const now = kidOf(shape, 'txBody')!
        body = { q: now.q, a: now.a, self: false, c: [] }
        if (cell) tpl.c.unshift(body)
        else tpl.c.push(body)
        tpl.self = false
      }
      body.c.push(...added)
      body.self = false
      this.lateShapes.set(key, serialize([tpl]))
    }
    this.genMaps.set(key, map)
    return !added.length && map.every((g, pi) => g.k === pi && g.runs.every((r, j) => r?.[0] === pi && r[1] === j))
  }

  /**
   * Writes `nodes` as the paragraphs of the text of shape `sid` (its table cell `cell`) on slide `index`. `map`: the
   * references they were built from (see `intern`). `size`: what the text takes, for a shape that grows to it.
   */
  private async writeParas(index: number, sid: number, cell: [number, number] | undefined, make: (key: string, orig: RNode, shape: RNode) => { nodes: RNode[]; map?: GenPara[] }, step: boolean, size?: TextSize): Promise<SlideModel> {
    const info = this.meta.slides[index]
    if (!info) throw new Error(`No slide #${index}`)
    const p = info.path
    await this.keepOriginal(p)
    const before = await this.pkg.text(p)
    const genBefore = this.genSnap(p)
    const curNodes = parseRaw(before)
    // a table cell (`a:tc`) holds its text like a shape (`p:sp`) does: an `txBody` of `a:p`
    const shape = cell ? findCell(curNodes, sid, cell) : findShape(curNodes, sid)
    // a shape added after the slide's original was taken is its own template
    const key = tkey(p, sid, cell)
    if (shape && !this.template(p, sid, cell)) {
      this.lateShapes.set(key, serialize([shape]))
      this.tplBase.set(key, kidsOf(kidOf(shape, 'txBody'), 'p').length)
    }
    const origShape = this.template(p, sid, cell)
    if (!shape || !origShape) throw new Error(cell ? `Cell ${cell} of table ${sid} not found` : `Shape ${sid} not found`)
    const { nodes, map } = make(key, origShape, shape)
    await this.linkRels(p, nodes)
    let txBody = kidOf(shape, 'txBody')
    if (!txBody) {
      const P = prefixOf(shape.q)
      const origBody = kidOf(origShape, 'txBody')
      const A = prefixOf((kidOf(origBody, 'bodyPr') ?? kidsOf(origBody, 'p')[0] ?? nodes[0])?.q ?? 'a:x') || 'a:'
      txBody = el((cell ? A : P) + 'txBody', {}, [el(A + 'bodyPr'), el(A + 'lstStyle')])
      // in a cell the text body comes before the cell properties
      if (cell) shape.c.unshift(txBody)
      else shape.c.push(txBody)
      shape.self = false
    }
    const had = serialize(kidsOf(txBody, 'p'))
    const keep = txBody.c.filter((c) => !(isNode(c) && local(c.q) === 'p'))
    txBody.c = [...keep, ...nodes]
    txBody.self = false
    const read = size && !cell ? await this.slide(index) : undefined
    const sized = !!read && (fitToText(curNodes, shape, read, sid, size!) || shrinkText(shape, read, sid, size!))
    if (sized || serialize(nodes) !== had) await this.dropFallback(p, curNodes, shape)
    const text = serialize(curNodes)
    this.pkg.setPart(p, text)
    this.intern(p, sid, cell, shape, map)
    if (step) this.textRun++
    if (text !== before) {
      const top = this.undoStack[this.undoStack.length - 1]
      if (!step && top?.text === key && top.after === before && top.gen) {
        top.after = text
        top.gen[1] = this.genSnap(p)
      } else {
        this.undoStack.push({ path: p, before, after: text, text: key, gen: [genBefore, this.genSnap(p)], of: this.textRun })
        if (this.undoStack.length > 200) this.undoStack.shift()
      }
      this.redoStack = []
    }
    return this.slide(index)
  }

  /**
   * Gives the links put in paragraphs (`LINK_TO`) their relationships. An id is made from the address, so that every
   * copy of a room writes the same. An address that would run something is left out.
   */
  private async linkRels(path: string, paras: RNode[]) {
    const found: [rPr: RNode, link: RNode, to: string][] = []
    const look = (n: RNode) => {
      for (const c of n.c) {
        if (!isNode(c)) continue
        const to = local(c.q) === 'hlinkClick' ? getAttr(c, LINK_TO) : undefined
        if (to !== undefined) found.push([n, c, to])
        else look(c)
      }
    }
    paras.forEach(look)
    if (!found.length) return
    const ids = await this.pkg.addRels(path, `${REL_NS}/hyperlink`, found.filter((f) => safeHref(f[2])).map((f) => f[2]), true, true)
    for (const [rPr, link, to] of found) {
      const id = ids.get(to)
      if (id === undefined) rPr.c.splice(rPr.c.indexOf(link), 1)
      else (setAttr(link, LINK_TO, undefined), setAttr(link, 'r:id', id))
      rPr.self = rPr.c.length === 0
    }
  }

  /** how many steps there are to take back besides those of the text entered last */
  get enteredAt(): number {
    return this.undoStack.filter((e) => e.of !== this.textRun).length
  }

  /**
   * The text entered last is as it was entered again (all that was typed is undone): the steps it made are no edit to
   * take back, so they go, and its slide is as before them. Null when there are none, or other edits came after.
   */
  async forgetText(): Promise<{ index: number; model: SlideModel } | null> {
    const from = this.undoStack.findIndex((e) => e.of === this.textRun)
    const tail = from < 0 ? [] : this.undoStack.slice(from)
    const first = tail[0]
    if (!first?.text || !first.gen || tail.some((e) => e.of !== this.textRun || e.text !== first.text)) return null
    this.undoStack.length -= tail.length
    this.pkg.setPart(first.path, first.before)
    this.genRestore(first.path, first.gen[0])
    const index = this.meta.slides.findIndex((s) => s.path === first.path)
    return index < 0 ? null : { index, model: await this.slide(index) }
  }

  /**
   * Rewrites the paragraphs of shape `sid` on slide `index` and returns the re-rendered slide.
   * `step`: the edit begins a step of its own for undo (the text was just entered). Without it, typing that goes on in
   * the text the last edit was of is one step with it. `size`: what the text takes as laid out, for a shape that grows
   * to its text (`autofit: 'shape'`): it gets that size in the same step.
   */
  async setText(index: number, sid: number, paras: PParaSpec[], cell?: [number, number], step = false, size?: TextSize): Promise<SlideModel> {
    return this.writeParas(index, sid, cell, (key, orig, shape) => this.buildParas(key, orig, shape, paras), step, size)
  }

  /**
   * The paragraphs an edit of a text (`setText`) writes, as XML: what a collaboration shares of it. The references of
   * `paras` (`k`, `src`) mean something in this copy only (its templates are its own); the paragraphs they give are
   * what every copy writes (`setTextXml`).
   */
  async textXml(index: number, sid: number, paras: PParaSpec[], cell?: [number, number]): Promise<{ xml: string[]; map: GenPara[] }> {
    const info = this.meta.slides[index]
    if (!info) throw new Error(`No slide #${index}`)
    const p = info.path
    await this.keepOriginal(p)
    const key = tkey(p, sid, cell)
    let orig = this.template(p, sid, cell)
    const nodes = parseRaw(await this.pkg.text(p))
    const shape = cell ? findCell(nodes, sid, cell) : findShape(nodes, sid)
    if (!shape) throw new Error(cell ? `Cell ${cell} of table ${sid} not found` : `Shape ${sid} not found`)
    if (!orig) {
      this.lateShapes.set(key, serialize([shape]))
      this.tplBase.set(key, kidsOf(kidOf(shape, 'txBody'), 'p').length)
      orig = this.template(p, sid, cell)!
    }
    const made = this.buildParas(key, orig, shape, paras)
    return { xml: made.nodes.map((n) => serialize(n)), map: made.map }
  }

  /**
   * Writes paragraphs given as XML (see `textXml`) as the text of shape `sid`: nothing of this copy's templates goes
   * into them, so every copy that holds the shape writes the same. `map`: the references they were built from here,
   * when they were (the copy that made the edit).
   */
  async setTextXml(index: number, sid: number, xml: string[], cell?: [number, number], map?: GenPara[], step = false, size?: TextSize): Promise<SlideModel> {
    const nodes = xml.map(paraNode)
    return this.writeParas(index, sid, cell, () => ({ nodes, map }), step, size)
  }

  /**
   * The run maps of the texts of slide `path` made again from its XML as it is (see `intern`): its shapes were put
   * back to what they were (an operation taken back), or written by someone else, and what the maps said of their
   * runs is no longer what the runs are. `tops`: only the texts in the top-level elements with these ids.
   */
  async syncText(path: string, tops?: ReadonlySet<number>) {
    await this.keepOriginal(path)
    const nodes = parseRaw(await this.pkg.text(path))
    const original = this.originals.get(path)
    this.syncing = original === undefined ? undefined : { path, nodes: parseRaw(original), found: new Map() }
    // (of two shapes with one id the first is the one a text edit finds: its text is the text of that id)
    const seen = new Set<string>()
    const sync = (sid: number, cell: [number, number] | undefined, shape: RNode) => {
      const key = tkey(path, sid, cell)
      if (seen.has(key)) return
      seen.add(key)
      // (a text nothing was ever said of, in a shape that has no template: it is read as it is)
      if (!this.genMaps.has(key) && !this.template(path, sid, cell)) return
      if (this.intern(path, sid, cell, shape)) this.genMaps.delete(key)
    }
    const idOfEl = (c: RNode) => {
      for (const k of c.c) {
        if (!isNode(k) || !/^nv\w+Pr$/.test(local(k.q))) continue
        const id = getAttr(kidOf(k, 'cNvPr') ?? c, 'id')
        return id !== undefined ? Number(id) : undefined
      }
      return undefined
    }
    const visit = (n: RNode) => {
      walkOoxml(n, (c) => {
        const l = local(c.q)
        if (l === 'sp') {
          const id = idOfEl(c)
          if (id !== undefined && kidOf(c, 'txBody')) sync(id, undefined, c)
          return true
        }
        if (l === 'graphicFrame') {
          const id = idOfEl(c)
          let tbl: RNode | undefined
          walkOoxml(c, (t) => {
            if (tbl) return true
            if (local(t.q) === 'tbl') tbl = t
            return !!tbl
          })
          if (id !== undefined && tbl) kidsOf(tbl, 'tr').forEach((tr, r) => kidsOf(tr, 'tc').forEach((tc, col) => kidOf(tc, 'txBody') && sync(id, [r, col], tc)))
          return true
        }
      })
    }
    for (const n of nodes) {
      if (!isNode(n)) continue
      if (!tops) {
        visit(n)
        continue
      }
      // the top-level elements of the shape tree named by `tops`
      walkOoxml(n, (c) => {
        if (local(c.q) !== 'spTree') return
        for (const top of kidsOf(c)) {
          const id = idOfEl(top)
          if (id !== undefined && tops.has(id)) visit({ q: 'x', a: '', self: false, c: [top] })
        }
        return true
      })
    }
    this.syncing = undefined
  }

  async save(): Promise<Blob> {
    // What a save adds (the comment parts, the slides' links to them) and drops (what deleted shapes leave) is done in
    // a copy of the package: the presentation goes on as it was, and what it saves later is what a copy that never
    // saved does.
    const pkg = this.pkg.fork()
    if (this.keepDeleted) writeDeleted(pkg, this.deleted)
    else {
      if (await dropDeleted(pkg, this.meta.slides.map((s) => s.path), this.deleted)) await dropThumbnail(pkg)
      if (pkg.has(DELETED_PART)) pkg.setPart(DELETED_PART, null)
    }
    // (also when a shape a thread was anchored to moved from under it: the file would give the thread back elsewhere)
    if (this.comments.dirty || (await staleAnchors(pkg, this.comments, this.meta.slides))) await writePptxComments(pkg, this.mainPath, this.comments, this.meta.slides)
    return pkg.save(PPTX_MIME)
  }
}

function clrMapOf(root: XEl, inherited: Record<string, string>): Record<string, string> {
  const ovr = path(root, 'clrMapOvr', 'overrideClrMapping')
  return ovr ? { ...ovr.a } : inherited
}
