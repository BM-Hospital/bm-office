import { COLOR_TAGS, colorOf, drawingColor, hexToRgb, rgbToHex, type ColorCtx } from '../graphics/color'
import { linkedFrame } from './linked'
import { throughGroup } from './group'
import { frameCrop, stretched } from './picfill'
import { cssFont } from '../font/families'
import { dateFieldText } from './date'
import { listCounter } from './numbering'
import { readItems } from './paras'
import { adjValues, geomDef, geomPaths, type GeomDef, type GeomPath } from './geometry'
import { patternMix } from './paint'
import { ommlText } from '../math/linear'
import { ommlMathml } from '../math/omml-mathml'
import { isSymbolFont, symbolShown, symbolTyped } from '../graphics/symbol'
import { isCompound } from './lines'
import { hash128, hexOf } from '../utils/hash'
import { labelColor, type DiagramColors, type DiagramDrawing } from './diagram'
import { type Rels } from '../archive/opc'
import { type Theme } from '../graphics/theme'
import { emuToPx } from '../graphics/units'
import { kid, kids, num, path, textOf, type XEl } from '../xml/parser'
import { parseColor } from '../draw/path'
import type { Effects, ClickAction, ShowJump, Box, EndSize, Fill, PicFx, PresentationMeta, Shadow, SlideEl, RunLook, Stroke, SlideTabStop, TCell, TextBody, Tiling, TPara, TRun } from './types'
import { dict, own } from '../utils/dict'

export interface GenPara {
  k?: number
  runs: ([number, number] | undefined)[]
}

export const FILLS = new Set(['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill'])
interface RunProps {
  sz?: number
  b?: boolean
  i?: boolean
  /** the value of `u` */
  u?: string
  strike?: boolean
  color?: string
  line?: TRun['line']
  hollow?: true
  grad?: string
  /** the underline's color as `a:uFill` says it, and as `a:uLn` does */
  uFill?: string
  uLn?: string
  font?: string
  /** the typeface `latin` names, and the one `sym` does: either may be a symbol font */
  face?: string
  sym?: string
  baseline?: number
  cap?: string
  spc?: number
  hl?: string
}

interface LvlProps {
  algn?: TPara['algn']
  rtl?: boolean
  marL?: number
  indent?: number
  lnPct?: number
  lnPts?: number
  bef?: { pct?: number; pts?: number }
  aft?: { pct?: number; pts?: number }
  bu?: { kind: 'none' | 'char' | 'auto' | 'blip'; char?: string; autoType?: string; startAt?: number; blip?: XEl }
  buClr?: string
  buFont?: string
  /** a bullet's size: a part of the text's, or its own in pt (neither: the text's) */
  buSz?: { pct?: number; pts?: number }
  tabs?: SlideTabStop[]
  tabDef?: number
  r: RunProps
}

type Levels = LvlProps[]

/** the pictures of a part's bullets (`buBlip`), looked for once in a part */
const blipsOf = new WeakMap<XEl, Set<XEl>>()
function bulletBlips(root: XEl): Set<XEl> {
  let found = blipsOf.get(root)
  if (found) return found
  blipsOf.set(root, (found = new Set()))
  const open = [root]
  for (let e = open.pop(); e; e = open.pop()) {
    for (const c of e.c) {
      if (e.n === 'buBlip' && c.n === 'blip') found.add(c)
      open.push(c)
    }
  }
  return found
}

export interface Part {
  path: string
  root: XEl
  rels: Rels
  /** the pictures of the part's legacy drawing (VML) by shape id: what an embedded object shows */
  vml?: Map<string, string>
  spTree?: XEl
  byIdx: Map<string, XEl>
  byType: Map<string, XEl>
  /** a diagram's saved drawing and its colors: its shapes may say where their text stands, and of what color it is */
  diagram?: { drawing: DiagramDrawing; colors: DiagramColors | undefined }
}

export interface Master extends Part {
  theme: Theme
  themeRels: Rels
  clrMap: Record<string, string>
  title?: XEl
  body?: XEl
  other?: XEl
}

export interface Layout extends Part {
  master: Master
  clrMap: Record<string, string>
}

const ALGN: Record<string, TPara['algn']> = dict({ l: 'left', ctr: 'center', r: 'right', just: 'justify', dist: 'justify', thaiDist: 'justify', justLow: 'justify' })
const DASH: Record<string, string> = dict({
  dash: '4 3', sysDash: '3 1', dot: '1 1', sysDot: '1 1', lgDash: '8 3', dashDot: '4 3 1 3', lgDashDot: '8 3 1 3',
  lgDashDotDot: '8 3 1 3 1 3', sysDashDot: '3 1 1 1', sysDashDotDot: '3 1 1 1 1 1',
})

const TAB_ALGN: Record<string, SlideTabStop['a']> = dict({ l: 'left', ctr: 'center', r: 'right', dec: 'decimal' })
/** the schema allows a paragraph 32 tab stops */
const MAX_TABS = 32
/** the largest length the schema allows, EMU */
const MAX_COORD = 51206400
/** the widest line the schema takes */
const MAX_LINE = 20116800
/** what an outline of text of no width is drawn at (0.25 pt): PowerPoint draws it as a hairline */
const HAIRLINE = 3175
const clamp = (v: number, lo: number, hi: number) => Math.min(hi, Math.max(lo, v))

function nvPr(el: XEl): XEl | undefined {
  const nv = el.c[0]
  return nv ? kid(nv, 'nvPr') : undefined
}

function phOf(el: XEl): { type: string; idx?: string } | undefined {
  const ph = kid(nvPr(el), 'ph')
  if (!ph) return undefined
  return { type: ph.a.type ?? 'body', idx: ph.a.idx }
}

// A slide title as plain text: symbol-font characters (Wingdings arrows, check marks) have no glyph
// outside their font, so the usual ones become their Unicode look-alikes and the rest are dropped.
const plainTitle = (paras: string[]) => symbolShown(paras.join(' '), 'Wingdings').replace(/\uF0B7/g, '•').replace(/[\uF000-\uF0FF]/g, '').replace(/\s+/g, ' ').trim()

/** the text a run or field (`a:r`, `a:fld`) shows at `now`: an automatic date, else the text in the file */
const shownText = (c: XEl, now: Date) => (c.n === 'fld' ? dateFieldText(c.a.type, kid(c, 'rPr')?.a.lang, now) : undefined) ?? textOf(kid(c, 't'))

/** the look of text with these properties, as that of a run is told */
function runLook(rp: RunProps, fontScale: number): RunLook {
  return { sz: (rp.sz ?? 18) * fontScale, ...looks(rp), color: rp.color }
}

/** what of a run's properties its model holds */
function looks(rp: RunProps): Pick<TRun, 'b' | 'i' | 'u' | 'uStyle' | 'strike' | 'font' | 'baseline' | 'caps' | 'smallCaps' | 'spc' | 'sym' | 'symText' | 'hl' | 'line' | 'hollow' | 'grad' | 'uColor'> {
  const u = rp.u !== undefined && rp.u !== 'none'
  const sym = isSymbolFont(rp.sym) ? rp.sym : isSymbolFont(rp.face) ? rp.face : undefined
  return {
    b: rp.b, i: rp.i, u: rp.u === undefined ? undefined : u, strike: rp.strike, font: rp.font, baseline: rp.baseline, caps: rp.cap === undefined ? undefined : rp.cap === 'all', hl: rp.hl,
    ...(u && rp.u !== 'sng' ? { uStyle: rp.u } : {}),
    ...(rp.cap === 'small' ? { smallCaps: true } : {}),
    ...(rp.spc ? { spc: rp.spc } : {}),
    ...(sym ? { sym } : {}),
    ...(rp.line ? { line: rp.line } : {}),
    ...(rp.hollow ? { hollow: true as const } : {}),
    ...(rp.grad ? { grad: rp.grad } : {}),
    ...(u && (rp.uFill ?? rp.uLn) ? { uColor: rp.uFill ?? rp.uLn } : {}),
    // (the run's own font: not `a:sym` over another font, whose ordinary characters are that font's)
    ...(sym && rp.face === sym ? { symText: true as const } : {}),
  }
}

/** the characters an item of a paragraph shows: a run's or field's text, a line break, an equation in linear form */
export function itemText(c: XEl, now: Date, br = '\n'): string {
  if (c.n === 'r' || c.n === 'fld') return shownText(c, now)
  if (c.n === 'br') return br
  const math = (x: XEl): string =>
    x.n === 'm' ? x.c.filter((m) => m.n === 'oMath' || m.n === 'oMathPara').map(ommlText).join('') : x.n === 'r' || x.n === 'fld' ? textOf(kid(x, 't')) : ''
  const text = (c.n === 'm' ? math(c) : c.c.map(math).join('')).replace(/\s*[\r\n]\s*/g, ' ')
  // (one with nothing to read shows a box: what is there is seen, so that it is seen to be deleted)
  return text.trim() ? text : '\u25A1'
}

/** the color a slide's background shows through a chart, where it is not white: a gradient's is the mean of its stops */
export function colorUnder(bg: Fill | undefined): string | undefined {
  const colors = bg?.t === 'solid' ? [bg.c] : bg?.t === 'grad' ? (bg.css.match(/#[0-9a-f]{3,8}|rgba?\([^)]*\)/gi) ?? []) : []
  const seen = colors.map((c) => parseColor(c)).filter((c): c is NonNullable<typeof c> => !!c)
  if (!seen.length) return undefined
  const mean = (of: 'r' | 'g' | 'b') => Math.round(seen.reduce((a, c) => a + c[of] * c.a + 255 * (1 - c.a), 0) / seen.length)
  const hex = `#${(['r', 'g', 'b'] as const).map((k) => mean(k).toString(16).padStart(2, '0')).join('')}`
  return hex === '#ffffff' ? undefined : hex
}

/** the text of the title placeholder in a slide's shape tree (groups included), or '' */
export function titleOf(tree: XEl | undefined, now: Date): string {
  for (const c of tree?.c ?? []) {
    const t = c.n === 'grpSp' ? titleOf(c, now) : c.n === 'sp' && ['title', 'ctrTitle'].includes(phOf(c)?.type ?? '') ? plainTitle(kids(kid(c, 'txBody'), 'p').map((p) => readItems(p).map((c) => itemText(c, now, ' ')).join(''))) : ''
    if (t) return t
  }
  return ''
}

const masterType = (t: string) => (t === 'ctrTitle' ? 'title' : t === 'subTitle' || t === 'obj' ? 'body' : t)

export function indexPlaceholders(spTree: XEl | undefined) {
  const byIdx = new Map<string, XEl>()
  const byType = new Map<string, XEl>()
  const visit = (tree: XEl | undefined) => {
    for (const c of tree?.c ?? []) {
      if (c.n === 'grpSp') visit(c)
      const ph = phOf(c)
      if (!ph) continue
      if (ph.idx !== undefined && !byIdx.has(ph.idx)) byIdx.set(ph.idx, c)
      if (!byType.has(ph.type)) byType.set(ph.type, c)
    }
  }
  visit(spTree)
  return { byIdx, byType }
}

type Xform = (b: Box) => Box
export const identity: Xform = (b) => b

/** a fill that does not turn with its shape */
const isStill = (fill: XEl) => fill.a.rotWithShape === '0' || fill.a.rotWithShape === 'false'

/** the fill of the group an element is in, for an element with this box */
type GroupFill = (box?: Box) => Fill

function readXfrm(x: XEl | undefined): Box | undefined {
  if (!x) return undefined
  const off = kid(x, 'off')
  const ext = kid(x, 'ext')
  if (!off && !ext) return undefined
  const b: Box = {
    x: emuToPx(num(off?.a.x, 0)),
    y: emuToPx(num(off?.a.y, 0)),
    w: emuToPx(num(ext?.a.cx, 0)),
    h: emuToPx(num(ext?.a.cy, 0)),
  }
  const rot = num(x.a.rot)
  if (rot) b.rot = rot / 60000
  if (x.a.flipH === '1' || x.a.flipH === 'true') b.flipH = true
  if (x.a.flipV === '1' || x.a.flipV === 'true') b.flipV = true
  return b
}

const SHOW_JUMPS = new Map<string, ShowJump>([
  ['nextslide', 'next'],
  ['previousslide', 'previous'],
  ['firstslide', 'first'],
  ['lastslide', 'last'],
  ['lastslideviewed', 'lastviewed'],
  ['endshow', 'end'],
])

/** what tells a run's properties from another's: the editor joins only runs that have the same (`rp`) */
/** the first DrawingML run properties below `e` (those of the math's own runs say nothing of size or font) */
function drawingRPr(e: XEl): XEl | undefined {
  if (e.n === 'rPr' && (e.a.sz || e.a.lang)) return e
  for (const c of e.c) {
    const found = drawingRPr(c)
    if (found) return found
  }
  return undefined
}

function sigOfProps(rPr: XEl | undefined): { rp?: string } {
  return rPr && (rPr.c.length || Object.keys(rPr.a).length) ? { rp: hexOf(hash128(JSON.stringify([rPr.a, rPr.c])), 16) } : {}
}

/** of the elements of a line, those of which one takes the place of another: its fill, its dash, its joins */
const lineKind = (n: string) => (FILLS.has(n) ? 'fill' : /Dash$/.test(n) ? 'dash' : /^(round|bevel|miter)$/.test(n) ? 'join' : n)

/** a shape's line: what each of its chain says of it, the shape's own over what it inherits */
function lineOf(chain: XEl[]): XEl | undefined {
  let out: XEl | undefined
  for (const sp of chain) {
    const ln = path(sp, 'spPr', 'ln')
    if (!ln) continue
    out = out ? { ...ln, a: { ...out.a, ...ln.a }, c: [...ln.c, ...out.c.filter((x) => !ln.c.some((y) => lineKind(y.n) === lineKind(x.n)))] } : ln
  }
  return out
}

/** the color `t` of the way from `a` to `b` */
function between([a, b, t]: [XEl, XEl, number], cc: ColorCtx): string | undefined {
  const from = drawingColor(a, cc)
  const to = t ? drawingColor(b, cc) : undefined
  if (!from || !to || from.length !== 7 || to.length !== 7) return from
  const x = hexToRgb(from)
  return rgbToHex(hexToRgb(to).map((c, i) => x[i] + (c - x[i]) * t) as [number, number, number])
}

/** what the reading of shapes asks of the presentation they are in: a document's drawings have none */
interface Deck {
  meta: PresentationMeta
  genMap(path: string, sid: number, cell?: [number, number]): GenPara[] | undefined
  defaults: XEl | undefined
}

/** a diagram's drawing as elements of a document: with its theme's colors and fonts */
export function diagramElements(drawing: DiagramDrawing, theme: Theme, colors?: DiagramColors): SlideEl[] {
  return documentRenderer(new Map(), theme).diagram(drawing, colors)
}

/** a renderer of what a document draws: with the document's theme, and the relationships of the part it is in */
function documentRenderer(rels: Rels, theme: Theme, defaults?: XEl): SlideRenderer {
  const deck: Deck = { meta: { w: 0, h: 0, count: 0, firstNumber: 1, slides: [] }, genMap: () => undefined, defaults }
  const clrMap = { bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2' }
  const none: Part = { path: '', root: { n: 'x', a: {}, c: [], t: '' }, rels, spTree: undefined, byIdx: new Map(), byType: new Map() }
  return new SlideRenderer(deck, none, undefined, undefined, theme, clrMap, 0, new Map(), new Date())
}

/**
 * Reads the shapes, connectors, groups and pictures on a sheet (`xdr:sp`, `cxnSp`, `grpSp`, `pic`) as the elements a slide
 * has, each in the space its own `a:off` and `a:ext` are of. The charts in its groups are placeholders in `charts`, which
 * fills as they are met: the caller reads them.
 */
export function sheetElements(rels: Rels, theme: Theme) {
  const r = documentRenderer(rels, theme, SHEET_TEXT)
  r.sheet = true
  return {
    charts: r.charts,
    read(node: XEl): SlideEl[] {
      const out: SlideEl[] = []
      r.read({ n: 'x', a: {}, c: [node], t: '' }, identity, out)
      return out
    },
  }
}

/** the text a shape of a Word document holds (`wps:txbx`), with the shape and what its `wps:bodyPr` says */
export interface HeldText {
  content: XEl
  shape: SlideEl & { t: 'shape' }
  body: XEl | undefined
  /** the color the shape's style gives its text */
  color?: string
}

/**
 * A drawing of a Word document (`wps:wsp`, `pic:pic`, `wpg:wgp` or `wpc:wpc`) as the elements a slide has: both formats
 * are read by one reader and drawn by one rule. `place` puts the drawing's own frame where the document has it.
 */
export function wordElements(node: XEl, rels: Rels, theme: Theme, place: (b: Box) => Box) {
  const r = documentRenderer(rels, theme)
  const els: SlideEl[] = []
  r.read({ n: 'x', a: {}, c: [node], t: '' }, place, els)
  // the charts and diagrams in a group or a canvas: their frames hold a placeholder until the caller has read them
  return { els, texts: r.held, charts: r.charts, diagrams: r.diagrams }
}

/** what a `bodyPr` says of where text stands: the insets (px), the anchor and the direction */
export function bodyPlace(a: Record<string, string>): { ins: [number, number, number, number]; anchor: 't' | 'ctr' | 'b'; vert?: string } {
  return {
    ins: [emuToPx(num(a.lIns, 91440)), emuToPx(num(a.tIns, 45720)), emuToPx(num(a.rIns, 91440)), emuToPx(num(a.bIns, 45720))],
    anchor: a.anchor === 'ctr' ? 'ctr' : a.anchor === 'b' ? 'b' : 't',
    ...(a.vert && a.vert !== 'horz' ? { vert: a.vert } : {}),
  }
}

export class SlideRenderer {
  /** the text of the slide's title placeholder, once walked */
  title: string | undefined
  /** chart frames walked: their placeholders and their chart parts, read after the walk */
  readonly charts: { el: SlideEl & { t: 'placeholder' }; target: string }[] = []
  /** SmartArt frames, as `charts`: their data parts, the part each is on, and its own size (px) */
  readonly diagrams: { el: SlideEl & { t: 'placeholder' }; data: string; colors?: string; part: Part; id?: number; w: number; h: number }[] = []
  /** the frames of the slide's own groups, by id (see `SlideModel.groups`) */
  readonly groups: Record<number, Box> = {}
  /** the ids of the slide's own graphic frames */
  readonly frames: number[] = []
  /** the texts of a Word document's shapes, met in the walk (see `wordElements`) */
  readonly held: HeldText[] = []
  /** what is read is on a sheet (see `sheetElements`): drawn at sizes other than read at, so a custom outline keeps what it is worked out from */
  sheet = false
  constructor(
    private pres: Deck,
    private slide: Part,
    readonly layout: Layout | undefined,
    readonly master: Master | undefined,
    readonly theme: Theme,
    readonly clrMap: Record<string, string>,
    private index: number,
    private tableStyles: Map<string, XEl>,
    /** the date automatic date fields show */
    private now: Date,
  ) {}

  /** what `tree`, of the part this renderer was made for, shows */
  read(tree: XEl, xf: Xform, out: SlideEl[]): void {
    // (a sheet's shapes are read as of a part that is not the slide's own: none is selected or typed in as a slide's is)
    this.walk(this.sheet ? { ...this.slide } : this.slide, tree, xf, out, false)
  }

  private cc(phClr?: string): ColorCtx {
    return { theme: this.theme, clrMap: this.clrMap, phClr }
  }

  private font(typeface: string | undefined): string | undefined {
    if (!typeface) return undefined
    if (typeface.startsWith('+mj')) return cssFont(this.theme.major)
    if (typeface.startsWith('+mn')) return cssFont(this.theme.minor)
    return cssFont(typeface)
  }

  // ---- fills & lines --------------------------------------------------------

  /** `grp`: what `a:grpFill` stands for; `box`: the shape's, as it is turned and flipped */
  fill(parent: XEl | undefined, rels: Rels, phClr?: string, grp?: GroupFill, box?: Box): Fill | undefined {
    if (!parent) return undefined
    for (const c of parent.c) {
      switch (c.n) {
        case 'noFill':
          return { t: 'none' }
        case 'grpFill':
          return grp?.(box) ?? { t: 'none' }
        case 'solidFill': {
          const col = colorOf(c, this.cc(phClr))
          return col ? { t: 'solid', c: col } : undefined
        }
        case 'gradFill': {
          const stops = kids(kid(c, 'gsLst'), 'gs')
            .map((g) => ({ pos: (num(g.a.pos, 0)! / 1000) | 0, col: colorOf(g, this.cc(phClr)) }))
            .filter((s) => s.col)
            .sort((a, b) => a.pos - b.pos)
          if (!stops.length) return undefined
          if (stops.length === 1) return { t: 'solid', c: stops[0].col! }
          const list = stops.map((s) => `${s.col} ${s.pos}%`).join(', ')
          const round = kid(c, 'path')
          // drawn in the shape's own space: a gradient that does not turn with the shape is turned and flipped back
          const still = isStill(c) ? box : undefined
          if (round) {
            // where the first color sits: the middle of the rectangle `fillToRect` leaves (a side it does not say: the
            // box's), which may be outside the box
            const to = kid(round, 'fillToRect')
            let [l, t, r, b] = (['l', 't', 'r', 'b'] as const).map((k) => clamp(num(to?.a[k], 0)! / 100000, -10, 10))
            for (let k = Math.round((still?.rot ?? 0) / 90) & 3; k > 0; k--) [l, t, r, b] = [t, r, b, l]
            if (still?.flipH) [l, r] = [r, l]
            if (still?.flipV) [t, b] = [b, t]
            const x = +((l + 1 - r) * 50).toFixed(3)
            const y = +((t + 1 - b) * 50).toFixed(3)
            const at = x === 50 && y === 50 ? '' : ` at ${x}% ${y}%`
            return { t: 'grad', css: `radial-gradient(circle${at}, ${list})`, ...(round.a.path === 'rect' ? { rect: [l, t, r, b] as [number, number, number, number] } : {}) }
          }
          let ang = num(kid(c, 'lin')?.a.ang, 0)! / 60000
          ang -= still?.rot ?? 0
          if (still?.flipH) ang = 180 - ang
          if (still?.flipV) ang = -ang
          ang = +((((ang + 90) % 360) + 360) % 360).toFixed(4)
          return { t: 'grad', css: `linear-gradient(${ang}deg, ${list})` }
        }
        case 'blipFill': {
          const id = kid(c, 'blip')?.a['r:embed']
          const rel = id ? rels.get(id) : undefined
          if (!rel || rel.external) return undefined
          const fx = this.effects(kid(c, 'blip'), phClr)
          const picture = { t: 'img' as const, target: rel.target, ...(fx ? { fx } : {}), ...(isStill(c) ? { still: true } : {}) }
          const tile = kid(c, 'tile')
          if (!tile) {
            const at = stretched(kid(c, 'srcRect')?.a, kid(kid(c, 'stretch'), 'fillRect')?.a)
            return { ...picture, tile: false, ...(at ? { at } : {}) }
          }
          const flip = tile.a.flip === 'x' || tile.a.flip === 'y' || tile.a.flip === 'xy' ? tile.a.flip : undefined
          const tiling: Tiling = { tx: emuToPx(num(tile.a.tx, 0)), ty: emuToPx(num(tile.a.ty, 0)), sx: num(tile.a.sx, 100000)! / 100000, sy: num(tile.a.sy, 100000)! / 100000, ...(flip ? { flip } : {}), ...(tile.a.algn ? { algn: tile.a.algn } : {}) }
          return { ...picture, tile: true, tiling }
        }
        case 'pattFill': {
          const col = colorOf(kid(c, 'fgClr'), this.cc(phClr))
          // (a pattern with no background color of its own has a white one, as PowerPoint draws it)
          const bg = colorOf(kid(c, 'bgClr'), this.cc(phClr)) ?? '#ffffff'
          return col ? { t: 'solid', c: col, patt: { prst: c.a.prst || 'pct5', bg } } : undefined
        }
      }
    }
    return undefined
  }

  /** a fill of the theme's lists: the ids it names are the theme part's own */
  private themeFill(ref: XEl | undefined, box?: Box): Fill | undefined {
    if (!ref) return undefined
    const idx = num(ref.a.idx, 0)!
    if (!idx) return undefined
    const phClr = colorOf(ref, this.cc())
    const list = idx >= 1001 ? this.theme.bgFillStyles : this.theme.fillStyles
    const style = list[(idx >= 1001 ? idx - 1001 : idx - 1)]
    if (!style) return phClr ? { t: 'solid', c: phClr } : undefined
    return this.fill({ n: 'x', a: {}, c: [style], t: '' }, this.master?.themeRels ?? new Map(), phClr, undefined, box) ?? (phClr ? { t: 'solid', c: phClr } : undefined)
  }

  /**
   * The effects of a shape or a picture: its own list (the last of the placeholder chain that has one; an empty one means
   * none), else the theme's effect style its style names
   */
  private effectList(chain: XEl[], effectRef: XEl | undefined): { list?: XEl; phClr?: string } {
    let list: XEl | undefined
    for (let i = chain.length - 1; i >= 0 && !list; i--) list = path(chain[i], 'spPr', 'effectLst')
    let phClr: string | undefined
    if (!list && effectRef) {
      const idx = num(effectRef.a.idx, 0)!
      const style = idx > 0 ? this.theme.effectStyles?.[idx - 1] : undefined
      list = kid(style, 'effectLst')
      phClr = colorOf(effectRef, this.cc())
    }
    return { list, phClr }
  }

  /** glow, soft edges and inner shadow (a reflection is not drawn). The lengths are the file's: each up to 200 px */
  private outlineEffects(chain: XEl[], effectRef: XEl | undefined, box: Box): Effects | undefined {
    const { list, phClr } = this.effectList(chain, effectRef)
    if (!list) return undefined
    const length = (v: string | undefined) => emuToPx(clamp(num(v, 0)!, 0, 1905000))
    const out: Effects = {}
    const glow = kid(list, 'glow')
    const gc = glow && colorOf(glow, this.cc(phClr))
    const r = length(glow?.a.rad)
    if (gc && r > 0) out.glow = { c: gc, r }
    // (no wider than what is left of the outline: edges that meet in the middle leave a faint blot, not nothing)
    const soft = Math.min(length(kid(list, 'softEdge')?.a.rad), Math.min(box.w, box.h) / 2)
    if (soft > 0) out.soft = soft
    const inner = kid(list, 'innerShdw')
    const ic = inner && colorOf(inner, this.cc(phClr))
    if (ic) {
      const dist = length(inner!.a.dist)
      const dir = ((num(inner!.a.dir, 0)! / 60000) * Math.PI) / 180
      out.inner = { c: ic, blur: length(inner!.a.blurRad), dx: +(dist * Math.cos(dir)).toFixed(3), dy: +(dist * Math.sin(dir)).toFixed(3) }
    }
    return Object.keys(out).length ? out : undefined
  }

  /** a shape's outer shadow */
  private shadow(chain: XEl[], effectRef: XEl | undefined, rot = 0): Shadow | undefined {
    const { list, phClr } = this.effectList(chain, effectRef)
    const sh = kid(list, 'outerShdw')
    if (!sh) return undefined
    const c = colorOf(sh, this.cc(phClr))
    if (!c) return undefined
    const dist = emuToPx(num(sh.a.dist, 0))
    // drawn in the shape's own space: a shadow that does not turn with the shape is turned back by its turn
    const turns = sh.a.rotWithShape === undefined || sh.a.rotWithShape === '1' || sh.a.rotWithShape === 'true'
    const dir = ((num(sh.a.dir, 0)! / 60000 - (turns ? 0 : rot)) * Math.PI) / 180
    const sx = num(sh.a.sx, 100000)! / 100000
    const sy = num(sh.a.sy, 100000)! / 100000
    return {
      c,
      blur: Math.max(0, emuToPx(num(sh.a.blurRad, 0))),
      dx: +(dist * Math.cos(dir)).toFixed(3),
      dy: +(dist * Math.sin(dir)).toFixed(3),
      ...(sx !== 1 ? { sx } : {}),
      ...(sy !== 1 ? { sy } : {}),
      ...(sh.a.algn && sh.a.algn !== 'b' ? { algn: sh.a.algn } : {}),
    }
  }

  /** the slide a link goes to: one named by its relationship, or the first, last, next or previous */
  private jumpOf(action: string | undefined, rel: { target: string; external?: boolean } | undefined): number | undefined {
    const slides = this.pres.meta.slides
    // (a slide of the package named by its relationship, also without PowerPoint's action, as converters write it)
    if (action?.startsWith('ppaction://hlinksldjump') || (rel && !rel.external && !action)) {
      if (!rel || rel.external) return undefined
      const i = slides.findIndex((s) => s.path === rel.target)
      return i >= 0 ? i : undefined
    }
    const show = /^ppaction:\/\/hlinkshowjump\?jump=(\w+)/.exec(action ?? '')?.[1]
    if (!show || !slides.length) return undefined
    if (show === 'firstslide') return 0
    if (show === 'lastslide') return slides.length - 1
    if (show === 'nextslide') return this.index + 1 < slides.length ? this.index + 1 : undefined
    if (show === 'previousslide') return this.index > 0 ? this.index - 1 : undefined
    return undefined
  }

  /** what an `a:hlinkClick`, of a run or of a shape, does; undefined: nothing a show does (a sound, a macro, a file) */
  private actionOf(click: XEl | undefined, rels: Rels): ClickAction | undefined {
    if (!click) return undefined
    const id = click.a['r:id']
    const rel = id ? rels.get(id) : undefined
    // an address outside the package; a slide of this one is a jump, not an address
    const href = rel?.external ? rel.target : undefined
    const jump = this.jumpOf(click.a.action, rel)
    const name = /^ppaction:\/\/hlinkshowjump\?jump=(\w+)/.exec(click.a.action ?? '')?.[1]
    const show = name ? SHOW_JUMPS.get(name) : undefined
    if (href === undefined && jump === undefined && !show) return undefined
    return { ...(href !== undefined ? { href } : {}), ...(jump !== undefined ? { jump } : {}), ...(show ? { show } : {}) }
  }

  /** a fill as the one color a line can have: a pattern's colors mixed, a gradient's first stop */
  private lineColor(fill: Fill | undefined): string | undefined {
    if (fill?.t === 'solid') return fill.patt ? patternMix(fill.c, fill.patt.bg, fill.patt.prst) : fill.c
    return fill?.t === 'grad' ? /#[0-9a-f]{6}|rgba\([\d.,]+\)/i.exec(fill.css)?.[0] : undefined
  }

  private stroke(ln: XEl | undefined, lnRef: XEl | undefined, grp?: GroupFill): Stroke | undefined {
    const refIdx = num(lnRef?.a.idx, 0)!
    const refLn = refIdx ? this.theme.lineStyles[refIdx - 1] : undefined
    const refColor = lnRef ? colorOf(lnRef, this.cc()) : undefined
    if (ln && kid(ln, 'noFill')) return undefined
    let color = ln ? colorOf(kid(ln, 'solidFill'), this.cc(refColor)) : undefined
    if (!color && ln) {
      const gs = path(ln, 'gradFill', 'gsLst', 'gs')
      if (gs) color = colorOf(gs, this.cc(refColor))
    }
    if (!color && ln && kid(ln, 'pattFill')) color = this.lineColor(this.fill(ln, new Map(), refColor))
    // the group's fill as the line's: with none there, no line (not the style's)
    if (ln && kid(ln, 'grpFill')) {
      color = this.lineColor(grp?.())
      if (!color) return undefined
    }
    if (!color && refIdx) color = refColor ?? (refLn ? colorOf(kid(refLn, 'solidFill'), this.cc(refColor)) : undefined)
    if (!color) return undefined
    const wEmu = num(ln?.a.w) ?? num(refLn?.a.w) ?? 9525
    const dash = kid(ln, 'prstDash')?.a.val ?? kid(refLn, 'prstDash')?.a.val
    const s: Stroke = { c: color, w: Math.max(0.5, emuToPx(wEmu)) }
    const cmpd = ln?.a.cmpd ?? refLn?.a.cmpd
    if (isCompound(cmpd)) s.cmpd = cmpd
    if (dash && DASH[dash]) s.dash = DASH[dash].split(' ').map((d) => +(Number(d) * s.w).toFixed(2)).join(' ')
    const headEnd = kid(ln, 'headEnd') ?? kid(refLn, 'headEnd')
    const tailEnd = kid(ln, 'tailEnd') ?? kid(refLn, 'tailEnd')
    const size = (v: string | undefined): EndSize | undefined => (v === 'sm' || v === 'lg' ? v : undefined)
    const head = headEnd?.a.type
    const tail = tailEnd?.a.type
    if (head && head !== 'none') {
      s.head = head
      if (size(headEnd!.a.w)) s.headW = size(headEnd!.a.w)
      if (size(headEnd!.a.len)) s.headLen = size(headEnd!.a.len)
    }
    if (tail && tail !== 'none') {
      s.tail = tail
      if (size(tailEnd!.a.w)) s.tailW = size(tailEnd!.a.w)
      if (size(tailEnd!.a.len)) s.tailLen = size(tailEnd!.a.len)
    }
    return s
  }

  lineColored(top: number): boolean {
    const el = this.shapeOf(top)
    if (!el) return false
    const { chain } = this.inheritChain(el, this.slide)
    const ln = lineOf(chain)
    // (a solid or gradient color; a pattern's or the group's is not counted, as operations have not counted it)
    if (!ln || kid(ln, 'noFill') || !this.boxOf(chain, ['spPr', 'xfrm'], identity)) return false
    const cc = this.cc(colorOf(path(el, 'style', 'lnRef'), this.cc()))
    return !!(colorOf(kid(ln, 'solidFill'), cc) ?? colorOf(path(ln, 'gradFill', 'gsLst', 'gs'), cc))
  }

  /** where the element `id` of the slide stands, what it takes from its layout and master included */
  placeOf(id: number): Box | undefined {
    const el = this.shapeOf(id)
    return el && this.boxOf(this.inheritChain(el, this.slide).chain, ['spPr', 'xfrm'], identity)
  }

  /** the shape of the slide with the id `id`, one of a group too */
  private shapeOf(id: number): XEl | undefined {
    const find = (tree: XEl | undefined): XEl | undefined => {
      for (const c of tree?.c ?? []) {
        if (Number(kid(c.c[0], 'cNvPr')?.a.id) === id) return c
        const held = c.n === 'grpSp' ? find(c) : undefined
        if (held) return held
      }
      return undefined
    }
    return find(this.slide.spTree)
  }

  background(): Fill | undefined {
    for (const part of [this.slide, this.layout, this.master]) {
      if (!part) continue
      const bg = path(part.root, 'cSld', 'bg')
      if (!bg) continue
      const bgPr = kid(bg, 'bgPr')
      if (bgPr) {
        const f = this.fill(bgPr, part.rels)
        if (f) return f
      }
      const ref = kid(bg, 'bgRef')
      if (ref) return this.themeFill(ref)
    }
    return { t: 'solid', c: own(this.theme.colors, this.clrMap.bg1 ?? 'lt1') ?? '#ffffff' }
  }

  // ---- text styles -----------------------------------------------------------

  private readRun(rPr: XEl | undefined, out: RunProps = {}): RunProps {
    if (!rPr) return out
    const a = rPr.a
    if (a.sz) out.sz = Number(a.sz) / 100
    if (a.b !== undefined) out.b = a.b === '1' || a.b === 'true'
    if (a.i !== undefined) out.i = a.i === '1' || a.i === 'true'
    if (a.u !== undefined) out.u = a.u
    if (a.strike !== undefined) out.strike = a.strike !== 'noStrike'
    if (a.baseline !== undefined) out.baseline = Number(a.baseline) / 1000
    if (a.cap !== undefined) out.cap = a.cap
    // (hundredths of a point, within what the schema allows)
    const spc = num(a.spc)
    if (spc !== undefined) out.spc = clamp(spc, -400000, 400000) / 100
    const sym = kid(rPr, 'sym')?.a.typeface
    if (sym !== undefined) out.sym = sym
    // the fill of the characters: one said here takes the place of the whole of an inherited one
    const fill = kid(rPr, 'solidFill')
    const grad = kid(rPr, 'gradFill')
    if (fill) {
      const c = colorOf(fill, this.cc())
      if (c) (out.color = c), (out.grad = out.hollow = undefined)
    } else if (grad) {
      const gs = path(grad, 'gsLst', 'gs')
      const c = gs && colorOf(gs, this.cc())
      const drawn = this.fill({ n: 'x', a: {}, c: [grad], t: '' }, new Map())
      if (c) (out.color = c), (out.grad = drawn?.t === 'grad' ? drawn.css : undefined), (out.hollow = undefined)
    } else if (kid(rPr, 'noFill')) (out.hollow = true), (out.grad = undefined)
    /** the one color of a line, or of what fills it */
    const ink = (e: XEl | undefined) => colorOf(kid(e, 'solidFill'), this.cc()) ?? colorOf(path(e, 'gradFill', 'gsLst', 'gs'), this.cc())
    const ln = kid(rPr, 'ln')
    if (ln) {
      const c = ink(ln) ?? out.line?.c
      const w = num(ln.a.w) !== undefined ? emuToPx(clamp(num(ln.a.w)!, HAIRLINE, MAX_LINE)) : (out.line?.w ?? emuToPx(9525))
      out.line = kid(ln, 'noFill') || !c ? undefined : { w, c }
    }
    if (kid(rPr, 'uFillTx')) out.uFill = undefined
    const uFill = ink(kid(rPr, 'uFill'))
    if (uFill) out.uFill = uFill
    if (kid(rPr, 'uLnTx')) out.uLn = undefined
    const uLn = ink(kid(rPr, 'uLn'))
    if (uLn) out.uLn = uLn
    const hl = colorOf(kid(rPr, 'highlight'), this.cc())
    if (hl) out.hl = hl
    const latin = kid(rPr, 'latin')?.a.typeface ?? kid(rPr, 'ea')?.a.typeface
    const f = this.font(latin)
    if (f) (out.font = f), (out.face = latin)
    return out
  }

  private readLvl(pPr: XEl | undefined, base: LvlProps): LvlProps {
    const out: LvlProps = { ...base, r: { ...base.r } }
    if (!pPr) return out
    const a = pPr.a
    if (a.algn) out.algn = ALGN[a.algn] ?? 'left'
    if (a.rtl !== undefined) out.rtl = a.rtl === '1' || a.rtl === 'true'
    if (a.marL !== undefined) out.marL = emuToPx(Number(a.marL))
    if (a.indent !== undefined) out.indent = emuToPx(Number(a.indent))
    const every = num(a.defTabSz)
    if (every !== undefined) out.tabDef = emuToPx(clamp(every, 0, MAX_COORD))
    for (const c of pPr.c) {
      switch (c.n) {
        case 'lnSpc': {
          const pct = num(kid(c, 'spcPct')?.a.val)
          const pts = num(kid(c, 'spcPts')?.a.val)
          if (pct !== undefined) (out.lnPct = pct / 100000), (out.lnPts = undefined)
          else if (pts !== undefined) (out.lnPts = pts / 100), (out.lnPct = undefined)
          break
        }
        case 'spcBef':
        case 'spcAft': {
          const pct = num(kid(c, 'spcPct')?.a.val)
          const pts = num(kid(c, 'spcPts')?.a.val)
          const v = pct !== undefined ? { pct: pct / 100000 } : { pts: (pts ?? 0) / 100 }
          if (c.n === 'spcBef') out.bef = v
          else out.aft = v
          break
        }
        case 'buNone':
          out.bu = { kind: 'none' }
          break
        case 'buChar':
          out.bu = { kind: 'char', char: c.a.char ?? '•' }
          break
        case 'buBlip':
          out.bu = { kind: 'blip', blip: kid(c, 'blip') }
          break
        case 'buAutoNum':
          out.bu = { kind: 'auto', autoType: c.a.type ?? 'arabicPeriod', startAt: num(c.a.startAt, 1) }
          break
        case 'buClr':
          out.buClr = colorOf(c, this.cc())
          break
        case 'buFont':
          out.buFont = c.a.typeface
          break
        case 'buSzTx':
          out.buSz = {}
          break
        case 'buSzPct':
          out.buSz = { pct: clamp(num(c.a.val, 100000)!, 25000, 400000) / 100000 }
          break
        case 'buSzPts':
          out.buSz = { pts: clamp(num(c.a.val, 1800)!, 100, 400000) / 100 }
          break
        // (the stops of the nearest that lists any: they are not added to those it inherits)
        case 'tabLst':
          out.tabs = kids(c, 'tab')
            .slice(0, MAX_TABS)
            .map((t): SlideTabStop => ({ pos: emuToPx(clamp(num(t.a.pos, 0)!, -MAX_COORD, MAX_COORD)), a: TAB_ALGN[t.a.algn] ?? 'left' }))
            .sort((x, y) => x.pos - y.pos)
          break
        case 'defRPr':
          this.readRun(c, out.r)
          break
      }
    }
    return out
  }

  /**
   * The part a picture bullet shows: its relationship is of the part that says `buBlip`, which the levels of text are
   * gathered from (the slide or its diagram, the layout, the master). A linked picture is not fetched.
   */
  private bulletPicture(blip: XEl | undefined, part: Part | undefined): string | undefined {
    if (!blip) return undefined
    const owner = [part ?? this.slide, this.layout, this.master].find((p) => p && bulletBlips(p.root).has(blip))
    const rel = owner?.rels.get(blip.a['r:embed'] ?? '')
    return rel && !rel.external ? rel.target : undefined
  }

  private levels(sources: (XEl | RunProps | undefined)[]): Levels {
    const out: Levels = []
    for (let l = 1; l <= 9; l++) {
      let cur: LvlProps = { r: {} }
      for (const src of sources) {
        if (!src) continue
        if (!('c' in src)) {
          cur = { ...cur, r: { ...cur.r, ...src } }
          continue
        }
        cur = this.readLvl(kid(src, 'defPPr'), cur)
        cur = this.readLvl(kid(src, `lvl${l}pPr`), cur)
      }
      out.push(cur)
    }
    return out
  }

  private textBody(
    txBody: XEl | undefined, chain: XEl[], ph: { type: string } | undefined,
    /** what a shape's style or a table's says of its text: over what is inherited, under what the text says itself */
    look?: RunProps, part?: Part, sid?: number, cell?: [number, number],
  ): TextBody | undefined {
    if (!txBody) return undefined
    const paras = kids(txBody, 'p')
    const empty = !paras.some((p) => readItems(p).some((c) => c.n !== 'br'))
    if (empty && sid === undefined) return undefined
    const gm = sid !== undefined ? this.pres.genMap(this.slide.path, sid, cell) : undefined
    const m = this.master
    let base: XEl | undefined
    if (ph) {
      const t = masterType(ph.type)
      base = t === 'title' ? m?.title : t === 'body' ? m?.body : m?.other
    }
    const sources: (XEl | RunProps | undefined)[] = ph ? [base] : [m?.other, this.pres.defaults]
    sources.push(look)
    for (const sp of chain) sources.push(path(sp, 'txBody', 'lstStyle'))
    const lv = this.levels(sources)

    // body properties: inherit along the chain
    const bodyAttrs: Record<string, string> = {}
    let autofit: XEl | undefined
    let fitKind: TextBody['autofit']
    for (const sp of chain) {
      const bp = path(sp, 'txBody', 'bodyPr')
      if (!bp) continue
      Object.assign(bodyAttrs, bp.a)
      const na = kid(bp, 'normAutofit')
      if (na) autofit = na
      // the last of the chain that says how text fits decides
      if (na) fitKind = 'norm'
      else if (kid(bp, 'spAutoFit')) fitKind = 'shape'
      else if (kid(bp, 'noAutofit')) fitKind = undefined
    }
    const fontScale = autofit ? num(autofit.a.fontScale, 100000)! / 100000 : 1
    const lnReduce = autofit ? num(autofit.a.lnSpcReduction, 0)! / 100000 : 0
    const { ins, anchor, vert } = bodyPlace(bodyAttrs)
    const count = listCounter()
    const rels = part?.rels ?? this.slide.rels
    const out: TPara[] = paras.map((p, pi) => {
      const pPr = kid(p, 'pPr')
      const lvl = Math.min(8, num(pPr?.a.lvl, 0)!)
      const L = this.readLvl(pPr, lv[lvl])
      const runs: TRun[] = []
      let j = 0
      // (the bullet follows the text's color where the first run is a link that states or inherits one)
      let lead: string | undefined
      for (const c of readItems(p)) {
        const src: [number, number] | undefined = gm ? gm[pi]?.runs[j++] : [pi, j++]
        if (c.n === 'r' || c.n === 'fld') {
          const rp = this.readRun(kid(c, 'rPr'), { ...L.r })
          const text = c.n === 'fld' && c.a.type === 'slidenum' ? String(this.pres.meta.firstNumber + this.index) : shownText(c, this.now)
          const click = path(c, 'rPr', 'hlinkClick')
          const { href, jump, show } = this.actionOf(click, rels) ?? {}
          // (a link, to an address or a slide, looks like one)
          const link = !!(click?.a['r:id'] && rels.get(click.a['r:id'])) || jump !== undefined || !!show
          // (a link may say to keep the text's color: `hlinkClr val="tx"`, in any of its extensions)
          const asText = kids(kid(click, 'extLst'), 'ext').some((e) => kid(e, 'hlinkClr')?.a.val === 'tx')
          if (link && !runs.length) lead = rp.color
          // (a link's own look is what its run says: an inherited gradient or lack of fill does not take its color)
          if (link && !asText && !this.readRun(kid(c, 'rPr')).color) rp.grad = rp.hollow = undefined
          runs.push({
            text,
            sz: (rp.sz ?? 18) * fontScale,
            ...looks(rp),
            // (a link, to an address or a slide, is underlined in the theme's link color unless its run says otherwise; a
            // jump to the next or previous slide has no relationship)
            u: (rp.u !== undefined && rp.u !== 'none') || link,
            // (a link's color is over what is inherited, a style's included: only the run's own color is over it)
            color: link && !asText ? (this.readRun(kid(c, 'rPr')).color ?? this.theme.colors.hlink) : rp.color,
            href, src, ...sigOfProps(kid(c, 'rPr')),
            ...(jump !== undefined ? { jump } : {}),
            ...(show ? { show } : {}),
            ...(c.n === 'fld' ? { fld: true } : {}),
          })
        } else if (c.n === 'br') {
          const rp = this.readRun(kid(c, 'rPr'), { ...L.r })
          runs.push({ text: '', br: true, sz: (rp.sz ?? 18) * fontScale, src, ...sigOfProps(kid(c, 'rPr')) })
        } else {
          // an equation is one thing in the text, as a field is: it looks as the first run of its math says
          const rp = this.readRun(drawingRPr(c), { ...L.r })
          const math = ommlMathml(c)
          runs.push({ text: itemText(c, this.now), sz: (rp.sz ?? 18) * fontScale, ...looks(rp), color: rp.color, src, fld: true, ...(math ? { math } : {}) })
        }
      }
      const endR = this.readRun(kid(p, 'endParaRPr'), { ...L.r })
      const firstSz = runs[0]?.sz ?? (endR.sz ?? 18) * fontScale
      const hasText = runs.some((r) => r.text)
      const auto = L.bu?.kind === 'auto' ? { type: L.bu.autoType ?? 'arabicPeriod', startAt: L.bu.startAt ?? 1 } : undefined
      const numbered = count({ lvl, auto, plain: !L.bu || L.bu.kind === 'none', text: hasText })
      let marker: TPara['bullet']
      if (L.bu && L.bu.kind !== 'none') {
        const sz = L.buSz?.pts !== undefined ? L.buSz.pts * fontScale : firstSz * (L.buSz?.pct ?? 1)
        const color = L.buClr ?? lead ?? runs[0]?.color ?? L.r.color
        const char = L.bu.char ?? '•'
        const img = L.bu.kind === 'blip' ? this.bulletPicture(L.bu.blip, part) : undefined
        marker = numbered !== undefined ? { text: numbered, sz, color } : img ? { text: char, sz, color, img } : { text: isSymbolFont(L.buFont) ? symbolShown(symbolTyped(char, L.buFont!), L.buFont!) : char, sz, color, font: L.buFont ? this.font(L.buFont) : undefined }
      }
      const spc = (v: LvlProps['bef']) => (!v ? 0 : v.pts !== undefined ? (v.pts * 4) / 3 : (v.pct ?? 0) * firstSz * 1.2 * (4 / 3))
      return {
        // (`l` and `r` are sides; a right-to-left paragraph that says none is at the right)
        algn: L.algn ?? (L.rtl ? 'right' : 'left'),
        ...(L.rtl ? { rtl: true } : {}),
        marL: L.marL ?? 0,
        indent: L.indent ?? 0,
        lnPct: L.lnPct !== undefined ? L.lnPct * (1 - lnReduce) : lnReduce ? 1 - lnReduce : undefined,
        lnPx: L.lnPts !== undefined ? (L.lnPts * 4) / 3 : undefined,
        spcBef: spc(L.bef),
        spcAft: spc(L.aft),
        ...(L.bef?.pct ? { befPct: true as const } : {}),
        ...(L.aft?.pct ? { aftPct: true as const } : {}),
        // (a paragraph with no text shows none; the editor shows it as soon as text is typed)
        ...(hasText ? { bullet: marker } : { bullet: undefined, ...(marker ? { emptyBullet: marker } : {}) }),
        ...(auto ? { auto } : {}),
        lvl: lvl || undefined,
        buKind: L.bu?.kind === 'char' || L.bu?.kind === 'blip' ? 'bullet' : L.bu?.kind === 'auto' ? 'number' : undefined,
        runs,
        endSz: (endR.sz ?? 18) * fontScale,
        ...(sid !== undefined ? { plain: runLook(L.r, fontScale), end: runLook(endR, fontScale) } : {}),
        ...(L.tabs?.length ? { tabs: L.tabs } : {}),
        ...(L.tabDef !== undefined && L.tabDef !== 96 ? { tabDef: L.tabDef } : {}),
        k: gm ? gm[pi]?.k : pi,
      }
    })
    const numCol = Math.min(16, Math.max(1, Math.floor(num(bodyAttrs.numCol, 1)!)))
    const rot = (num(bodyAttrs.rot, 0)! / 60000) % 360
    return {
      anchor, ins, wrap: bodyAttrs.wrap !== 'none', vert, paras: out, empty: empty || undefined,
      ...(empty && ph ? { ph: ph.type === 'title' || ph.type === 'ctrTitle' ? 'title' as const : ph.type === 'subTitle' ? 'subtitle' as const : 'text' as const } : {}),
      ...(bodyAttrs.anchorCtr === '1' || bodyAttrs.anchorCtr === 'true' ? { anchorCtr: true } : {}),
      ...(rot ? { rot } : {}),
      ...(numCol > 1 ? { cols: { n: numCol, spc: Math.max(0, emuToPx(num(bodyAttrs.spcCol, 0))) } } : {}),
      ...(fitKind ? { autofit: fitKind } : {}),
      ...(fontScale !== 1 ? { fontScale } : {}),
      ...(lnReduce ? { lnReduce } : {}),
    }
  }

  // ---- shape tree ----------------------------------------------------------------

  private inheritChain(el: XEl, part: Part): { chain: XEl[]; ph?: { type: string; idx?: string } } {
    const ph = phOf(el)
    if (!ph) return { chain: [el] }
    const chain: XEl[] = []
    const t = masterType(ph.type)
    if (part === this.slide) {
      const lph = this.layout ? (ph.idx !== undefined ? this.layout.byIdx.get(ph.idx) : undefined) ?? this.layout.byType.get(ph.type) : undefined
      const lt = lph ? phOf(lph)?.type ?? t : t
      const mph = this.master?.byType.get(masterType(lt)) ?? this.master?.byType.get(t)
      if (mph) chain.push(mph)
      if (lph) chain.push(lph)
    } else if (part === this.layout) {
      const mph = this.master?.byType.get(t)
      if (mph) chain.push(mph)
    }
    chain.push(el)
    return { chain, ph }
  }

  walk(part: Part, tree: XEl | undefined, xf: Xform, out: SlideEl[], skipPh: boolean, top?: number, inAction = false, grp?: GroupFill): void {
    if (!tree) return
    for (const c of tree.c) {
      if (skipPh && (c.n === 'sp' || c.n === 'pic') && phOf(c)) continue
      // a hidden object (of a group: with all it holds) is in no view and no export; the file keeps it
      // (a Word document's shape and group say it on a child of their own)
      const hidden = (kid(c, 'cNvPr') ?? kid(c.c[0], 'cNvPr'))?.a.hidden
      if (hidden === '1' || hidden === 'true') continue
      const idAttr = kid(c.c[0], 'cNvPr')?.a.id
      const myTop = top ?? (part === this.slide && idAttr ? Number(idAttr) : undefined)
      const start = out.length
      let action: ClickAction | undefined
      try {
        action = this.actionOf(kid(kid(c.c[0], 'cNvPr'), 'hlinkClick'), part.rels)
        switch (c.n) {
          case 'sp':
          case 'cxnSp':
          case 'wsp':
            this.shape(c, part, xf, out, inAction || !!action, grp)
            break
          case 'pic':
            this.pic(c, part, xf, out, grp)
            break
          case 'grpSp':
          case 'wgp':
          case 'wpc':
            this.group(c, part, xf, out, skipPh, myTop, inAction || !!action, grp)
            break
          case 'graphicFrame':
            if (part === this.slide && top === undefined && myTop !== undefined) this.frames.push(myTop)
            this.frame(c, part, xf, out)
            if (myTop !== undefined && top !== undefined) for (const e of out.slice(start)) e.framed = true
            break
        }
      } catch {
        // a single malformed shape must not break the slide
      }
      if (myTop !== undefined) for (let k = start; k < out.length; k++) out[k].top = myTop
      this.describe(c, out, start)
      // (of a group: what it holds does it too, unless it has its own, set in the walk inside)
      if (action) for (let k = start; k < out.length; k++) out[k].action ??= action
    }
  }

  /**
   * The alternative text of `el`, on what it drew from `start`: of a group, on the first element that has none of its
   * own (a group is no element here); of a shape, only where it is filled with a picture, which is what it then is.
   */
  private describe(el: XEl, out: SlideEl[], start: number) {
    const descr = (kid(el, 'cNvPr') ?? kid(el.c[0], 'cNvPr'))?.a.descr
    if (!descr) return
    const group = el.n === 'grpSp' || el.n === 'wgp' || el.n === 'wpc'
    const at = out.slice(start).find((e) => !e.alt && (group || e.t !== 'shape' || e.fill?.t === 'img'))
    if (at) at.alt = descr
  }

  private boxOf(chain: XEl[], xfrmPath: string[], xf: Xform): Box | undefined {
    for (let i = chain.length - 1; i >= 0; i--) {
      const b = readXfrm(path(chain[i], ...xfrmPath))
      if (b) return xf(b)
    }
    return undefined
  }

  /** the outline of a shape or picture: the last of its chain that says one */
  private geometry(chain: XEl[], box: Box): { geom: string; adj?: Record<string, number>; path?: string; paths?: GeomPath[]; def?: GeomDef } {
    for (let i = chain.length - 1; i >= 0; i--) {
      const pg = path(chain[i], 'spPr', 'prstGeom')
      if (pg) {
        return { geom: pg.a.prst ?? 'rect', adj: adjValues(kid(pg, 'avLst')) }
      }
      const cg = path(chain[i], 'spPr', 'custGeom')
      if (cg) {
        const def = geomDef(cg)
        const paths = customPaths(def, box)
        const plain = paths?.length === 1 && !paths[0].fill && paths[0].stroke === undefined
        return { geom: 'custom', def, ...(paths ? { path: paths.map((p) => p.d).join(' '), ...(plain ? {} : { paths }) } : {}) }
      }
    }
    return { geom: 'rect' }
  }

  private shape(el: XEl, part: Part, xf: Xform, out: SlideEl[], clicked: boolean, grp?: GroupFill) {
    const { chain, ph } = this.inheritChain(el, part)
    const box = this.boxOf(chain, ['spPr', 'xfrm'], xf)
    if (!box) return
    const style = kid(el, 'style')
    let fill: Fill | undefined
    // inherited placeholder fills resolve media against the current part (image fills on layouts are rare)
    for (let i = chain.length - 1; i >= 0 && !fill; i--) fill = this.fill(kid(chain[i], 'spPr'), part.rels, undefined, grp, box)
    if (!fill && style) fill = this.themeFill(kid(style, 'fillRef'), box)
    const ln = lineOf(chain)
    const stroke = this.stroke(ln, kid(style, 'lnRef'), grp)
    let { geom, adj, path: pathD, paths, def } = this.geometry(chain, box)
    if (el.n === 'cxnSp' && geom === 'rect') geom = 'line'
    const idAttr = path(el, 'nvSpPr', 'cNvPr')?.a.id
    // (a shape of an mc:Fallback stands in for what is not read here: its text is not typed in)
    const sid = part === this.slide && el.n === 'sp' && idAttr && !el.a['#fb'] ? Number(idAttr) : undefined
    const fontRef = kid(style, 'fontRef')
    const face = fontRef?.a.idx === 'major' ? this.theme.major : fontRef?.a.idx === 'minor' ? this.theme.minor : undefined
    // a diagram's colors part says the color of its text over what the quick style's reference does
    const tinted = part.diagram && labelColor(part.diagram.drawing, part.diagram.colors, el.a.modelId)
    const color = tinted ? between(tinted, this.cc()) : colorOf(fontRef, this.cc())
    const look: RunProps | undefined = fontRef || tinted ? { ...some('color', color), ...some('font', this.font(face)) } : undefined
    const text = el.n === 'sp' ? this.textBody(kid(el, 'txBody'), chain, ph, look, part, sid) : undefined
    // the slide's own title placeholder names the slide (outline, slide list)
    if (text && part === this.slide && this.title === undefined && (ph?.type === 'title' || ph?.type === 'ctrTitle')) {
      const t = plainTitle(text.paras.map((p) => p.runs.map((r) => r.br ? ' ' : r.text).join('')))
      if (t) this.title = t
    }
    // (a shape that draws nothing is kept where a click on it, or on its group, does something: the hot spot of a menu)
    // (the text of a Word document's shape is its document's, not this model's: it is laid over the shape)
    const held = el.n === 'wsp' ? path(el, 'txbx', 'txbxContent') : undefined
    const unseen = (!fill || fill.t === 'none') && !stroke && !text
    if (unseen && !clicked && !held) return
    const shadow = this.shadow(chain, kid(style, 'effectRef'), box.rot)
    const effects = this.outlineEffects(chain, kid(style, 'effectRef'), box)
    // a shape of a diagram's drawing says where its text stands (`txXfrm`, turned as it is): a box of its own for it
    const at = part.diagram && text ? readXfrm(kid(el, 'txXfrm')) : undefined
    // (the angle of `txXfrm` is from the shape's own: a shape a quarter turn round has its text upright by one back)
    const turn = at && ((at.rot ?? 0) + (readXfrm(path(el, 'spPr', 'xfrm'))?.rot ?? 0)) % 360
    const title = part === this.slide && (ph?.type === 'title' || ph?.type === 'ctrTitle')
    const shape: SlideEl = { t: 'shape', box, geom, adj, ...(title ? { isTitle: true as const } : {}), ...(def && this.sheet ? { frame: def } : (text || held) && def?.rect ? { frame: { av: def.av, gd: def.gd, rect: def.rect, cxn: [], paths: [] } } : {}), fill, stroke, text: at ? undefined : text, path: pathD, ...(paths ? { paths } : {}), sid, ...(shadow ? { shadow } : {}), ...(effects ? { effects } : {}), ...(unseen ? { unseen } : {}) }
    out.push(shape)
    if (held) this.held.push({ content: held, shape, body: kid(el, 'bodyPr'), ...(color ? { color } : {}) })
    if (at) out.push({ t: 'shape', box: xf({ ...at, rot: turn || undefined }), geom: 'rect', text })
  }

  private pic(el: XEl, part: Part, xf: Xform, out: SlideEl[], grp?: GroupFill) {
    const { chain } = this.inheritChain(el, part)
    const box = this.boxOf(chain, ['spPr', 'xfrm'], xf)
    if (!box) return
    const bf = kid(el, 'blipFill')
    const id = kid(bf, 'blip')?.a['r:embed']
    const rel = id ? part.rels.get(id) : undefined
    const link = !rel ? part.rels.get(kid(bf, 'blip')?.a['r:link'] ?? '') : undefined
    if (link?.external) return void out.push(linkedFrame(box, link.target, path(el, 'nvPicPr', 'cNvPr')?.a.descr))
    const crop = frameCrop(kid(bf, 'srcRect')?.a, kid(kid(bf, 'stretch'), 'fillRect')?.a)
    const video = !!kid(nvPr(el), 'videoFile') || !!kid(nvPr(el), 'audioFile')
    const fx = this.effects(kid(bf, 'blip'))
    const { geom, adj, path: pathD, paths } = this.geometry(chain, box)
    out.push({
      t: 'pic',
      box,
      target: rel && !rel.external ? rel.target : undefined,
      crop,
      stroke: this.stroke(lineOf(chain), path(el, 'style', 'lnRef'), grp),
      geom,
      ...(adj ? { adj } : {}),
      ...(pathD ? { path: pathD } : {}),
      ...(paths ? { paths } : {}),
      ...(fx ? { fx } : {}),
      video,
      ...((sh) => (sh ? { shadow: sh } : {}))(this.shadow(chain, path(el, 'style', 'effectRef'), box.rot)),
      ...((effects) => (effects ? { effects } : {}))(this.outlineEffects(chain, path(el, 'style', 'effectRef'), box)),
    })
  }

  /** the effects of a picture's `a:blip`: transparency and recoloring */
  private effects(blip: XEl | undefined, phClr?: string): PicFx | undefined {
    const fx: PicFx = {}
    const part = (v: string | undefined, def: number, min = 0) => Math.max(min, Math.min(1, num(v, def)! / 100000))
    for (const c of blip?.c ?? []) {
      if (c.n === 'alphaModFix') {
        const alpha = part(c.a.amt, 100000)
        if (alpha < 1) fx.alpha = alpha
      } else if (c.n === 'grayscl') fx.gray = true
      else if (c.n === 'biLevel') fx.biLevel = part(c.a.thresh, 50000)
      else if (c.n === 'lum') {
        const bright = part(c.a.bright, 0, -1)
        const contrast = part(c.a.contrast, 0, -1)
        if (bright || contrast) fx.lum = { bright, contrast }
      } else if (c.n === 'duotone') {
        const [a, b] = c.c.filter((x) => COLOR_TAGS.has(x.n)).map((x) => drawingColor(x, this.cc(phClr)))
        if (a && b) fx.duotone = [a, b]
      } else if (c.n === 'clrChange') {
        const [from, to] = ['clrFrom', 'clrTo'].map((n) => colorOf(kid(c, n), this.cc()))
        if (from && to) fx.change = { from, to }
      }
    }
    return Object.keys(fx).length ? fx : undefined
  }

  private group(el: XEl, part: Part, xf: Xform, out: SlideEl[], skipPh: boolean, top: number | undefined, inAction: boolean, outer?: GroupFill) {
    // what `a:grpFill` means inside: the group's own fill, which may itself be that of the group around it
    const fills = kid(el, 'grpSpPr')
    const grp: GroupFill = (box) => this.fill(fills, part.rels, undefined, outer, box) ?? { t: 'none' }
    const x = path(el, 'grpSpPr', 'xfrm')
    const off = kid(x, 'off')
    const ext = kid(x, 'ext')
    const chOff = kid(x, 'chOff')
    const chExt = kid(x, 'chExt')
    if (!off || !ext) return this.walk(part, el, xf, out, skipPh, top, inAction, grp)
    const sx = chExt && num(chExt.a.cx) ? num(ext.a.cx, 0)! / num(chExt.a.cx, 1)! : 1
    const sy = chExt && num(chExt.a.cy) ? num(ext.a.cy, 0)! / num(chExt.a.cy, 1)! : 1
    const frame = readXfrm(x)!
    const ch = { x: emuToPx(num(chOff?.a.x, 0)), y: emuToPx(num(chOff?.a.y, 0)), sx, sy }
    const local: Xform = (b) => xf(throughGroup(b, frame, ch))
    // a group of the slide itself (not one inside another): the frame the editor moves and sizes
    const id = Number(kid(el.c[0], 'cNvPr')?.a.id)
    if (part === this.slide && top !== undefined && id === top) this.groups[top] = xf(frame)
    this.walk(part, el, local, out, skipPh, top, inAction, grp)
  }

  private frame(el: XEl, part: Part, xf: Xform, out: SlideEl[]) {
    const raw = readXfrm(kid(el, 'xfrm'))
    if (!raw) return
    const box = xf(raw)
    const gd = path(el, 'graphic', 'graphicData')
    if (!gd) return
    const tbl = kid(gd, 'tbl')
    if (tbl) {
      const id = path(el, 'nvGraphicFramePr', 'cNvPr')?.a.id
      return void out.push(this.table(tbl, box, part, part === this.slide && id ? Number(id) : undefined))
    }
    const ole = kid(gd, 'oleObj')
    const olePic = kid(ole, 'pic')
    if (olePic) {
      const id = path(olePic, 'blipFill', 'blip')?.a['r:embed']
      const rel = id ? part.rels.get(id) : undefined
      return void out.push({ t: 'pic', box, target: rel?.target })
    }
    // no picture of its own: the one its shape of the legacy drawing shows
    const shown = ole?.a.spid ? part.vml?.get(ole.a.spid) : undefined
    if (shown) return void out.push({ t: 'pic', box, target: shown })
    const uri = gd.a.uri ?? ''
    const label = uri.includes('chart') ? 'Chart' : uri.includes('diagram') ? 'SmartArt' : uri.includes('ole') ? 'Embedded object' : 'Object'
    const ph: SlideEl & { t: 'placeholder' } = { t: 'placeholder', box, label }
    out.push(ph)
    const chart = uri.includes('chart') ? part.rels.get(kid(gd, 'chart')?.a['r:id'] ?? '') : undefined
    if (chart && !chart.external) this.charts.push({ el: ph, target: chart.target })
    const data = uri.includes('diagram') ? part.rels.get(kid(gd, 'relIds')?.a['r:dm'] ?? '') : undefined
    const colors = data && part.rels.get(kid(gd, 'relIds')?.a['r:cs'] ?? '')
    const id = path(el, 'nvGraphicFramePr', 'cNvPr')?.a.id
    if (data && !data.external) this.diagrams.push({ el: ph, data: data.target, ...(colors && !colors.external ? { colors: colors.target } : {}), part, ...(id ? { id: Number(id) } : {}), w: raw.w, h: raw.h })
  }

  /** the shapes of a diagram's saved drawing, where the drawing has them: none of them is edited */
  diagram(drawing: DiagramDrawing, colors?: DiagramColors): SlideEl[] {
    const out: SlideEl[] = []
    const part: Part = { path: drawing.path, root: drawing.tree, rels: drawing.rels, spTree: drawing.tree, byIdx: new Map(), byType: new Map(), diagram: { drawing, colors } }
    this.walk(part, drawing.tree, identity, out, false)
    return out
  }

  private table(tbl: XEl, box: Box, part: Part, sid?: number): SlideEl {
    const cols = kids(kid(tbl, 'tblGrid'), 'gridCol').map((g) => emuToPx(num(g.a.w, 0)))
    const tblPr = kid(tbl, 'tblPr')
    const flag = (k: string) => tblPr?.a[k] === '1' || tblPr?.a[k] === 'true'
    const styleId = kid(tblPr, 'tableStyleId')?.t.trim()
    // (a style the file names and does not define is one of PowerPoint's own: the two with no style are known by id,
    // any other is drawn as the default one)
    const ts = styleId ? (this.tableStyles.get(styleId) ?? plainTableStyle(styleId) ?? DEFAULT_TABLE_STYLE) : undefined
    const trs = kids(tbl, 'tr')
    const nRows = trs.length
    const nCols = cols.length
    const tableFill = this.fill(tblPr, part.rels)
    // a right-to-left table is the mirror image: its first column at the right, each cell's left there too
    const rtl = flag('rtl')

    const parts = (ri: number, ci: number): XEl[] => {
      const out: XEl[] = []
      const add = (n: string) => {
        const p = kid(ts, n)
        if (p) out.push(p)
      }
      add('wholeTbl')
      const bodyRi = ri - (flag('firstRow') ? 1 : 0)
      if (flag('bandRow') && bodyRi >= 0) add(bodyRi % 2 === 0 ? 'band1H' : 'band2H')
      const bodyCi = ci - (flag('firstCol') ? 1 : 0)
      if (flag('bandCol') && bodyCi >= 0) add(bodyCi % 2 === 0 ? 'band1V' : 'band2V')
      if (flag('firstCol') && ci === 0) add('firstCol')
      if (flag('lastCol') && ci === nCols - 1) add('lastCol')
      if (flag('lastRow') && ri === nRows - 1) add('lastRow')
      if (flag('firstRow') && ri === 0) add('firstRow')
      // the corner cells, over the row and the column they are in
      const corner = (row: string, col: string, at: string) => flag(row) && flag(col) && ri === (row === 'firstRow' ? 0 : nRows - 1) && ci === (col === 'firstCol' ? 0 : nCols - 1) && add(at)
      corner('lastRow', 'lastCol', 'seCell')
      corner('lastRow', 'firstCol', 'swCell')
      corner('firstRow', 'lastCol', 'neCell')
      corner('firstRow', 'firstCol', 'nwCell')
      return out
    }

    const rows = trs.map((tr, ri) => {
      const cells: TCell[] = kids(tr, 'tc').map((tc, ci) => {
        const tcPr = kid(tc, 'tcPr')
        let fill: Fill | undefined
        // what the table style says of the cell's text
        const look: RunProps = {}
        const bord: Record<string, Stroke | undefined> = dict({})
        for (const sp of parts(ri, ci)) {
          const tcStyle = kid(sp, 'tcStyle')
          const f = this.fill(kid(tcStyle, 'fill'), part.rels) ?? this.themeFill(kid(tcStyle, 'fillRef'))
          if (f) fill = f
          const bdr = kid(tcStyle, 'tcBdr')
          for (const side of bdr?.c ?? []) {
            const s = this.stroke(kid(side, 'ln'), kid(side, 'lnRef'))
            bord[side.n] = s
          }
          const tx = kid(sp, 'tcTxStyle')
          if (tx) {
            if (tx.a.b === 'on' || tx.a.b === 'off') look.b = tx.a.b === 'on'
            if (tx.a.i === 'on' || tx.a.i === 'off') look.i = tx.a.i === 'on'
            const c = colorOf(tx, this.cc()) ?? colorOf(kid(tx, 'fontRef'), this.cc())
            if (c) look.color = c
          }
        }
        const own = this.fill(tcPr, part.rels)
        if (own) fill = own
        const edge = (tag: string, side: 'left' | 'right' | 'top' | 'bottom', inner: 'insideV' | 'insideH', outer: boolean) => {
          const el = kid(tcPr, tag)
          if (el) return this.stroke(el, undefined)
          return outer ? bord[side] : bord[inner] ?? bord[side]
        }
        const textEl = kid(tc, 'txBody')
        // the text of a cell of the slide's own table is editable, so an empty one has a body too
        let text = this.textBody(textEl, textEl ? [tc] : [], undefined, look, part, sid, [ri, ci])
        if (!text && sid !== undefined && !(tc.a.hMerge === '1' || tc.a.vMerge === '1' || tc.a.hMerge === 'true' || tc.a.vMerge === 'true')) text = this.textBody({ n: 'txBody', a: {}, c: [{ n: 'p', a: {}, c: [], t: '' }], t: '' }, [tc], undefined, look, part, sid, [ri, ci])
        if (text) {
          const [l, r] = [emuToPx(num(tcPr?.a.marL, 91440)), emuToPx(num(tcPr?.a.marR, 91440))]
          text.ins = [rtl ? r : l, emuToPx(num(tcPr?.a.marT, 45720)), rtl ? l : r, emuToPx(num(tcPr?.a.marB, 45720))]
          text.anchor = tcPr?.a.anchor === 'ctr' ? 'ctr' : tcPr?.a.anchor === 'b' ? 'b' : 't'
          if (tcPr?.a.vert) text.vert = tcPr.a.vert !== 'horz' ? tcPr.a.vert : undefined
        } else text = undefined
        const diagonal = (tag: string, side: string) => (kid(tcPr, tag) ? this.stroke(kid(tcPr, tag), undefined) : bord[side])
        // (of a right-to-left table the cells are mirrored, their lines too)
        const [falls, rises] = rtl ? (['bltr', 'tlbr'] as const) : (['tlbr', 'bltr'] as const)
        const down = diagonal('lnTlToBr', 'tl2br')
        const up = diagonal('lnBlToTr', 'tr2bl')
        const [start, end] = [edge('lnL', 'left', 'insideV', ci === 0), edge('lnR', 'right', 'insideV', ci === nCols - 1)]
        return {
          text,
          fill: fill ?? tableFill,
          ...(down ? { [falls]: down } : {}),
          ...(up ? { [rises]: up } : {}),
          bl: rtl ? end : start,
          br: rtl ? start : end,
          bt: edge('lnT', 'top', 'insideH', ri === 0),
          bb: edge('lnB', 'bottom', 'insideH', ri === nRows - 1),
          colSpan: num(tc.a.gridSpan, 1)!,
          rowSpan: num(tc.a.rowSpan, 1)!,
          hidden: tc.a.hMerge === '1' || tc.a.vMerge === '1' || tc.a.hMerge === 'true' || tc.a.vMerge === 'true',
        }
      })
      return { h: emuToPx(num(tr.a.h, 0)), cells }
    })
    return { t: 'table', box, cols, rows, sid, ...(rtl ? { rtl } : {}) }
  }
}

/** `v` under `key`, or nothing at all: what is not said does not hide what is inherited */
const some = <K extends string>(key: K, v: string | undefined) => (v ? ({ [key]: v } as Record<K, string>) : {})

const NO_STYLE_NO_GRID = '{2D5ABB26-0587-4C30-8999-92F81FD0307C}'
const NO_STYLE_TABLE_GRID = '{5940675A-B579-460E-94D1-54222C63F5DA}'

/** an element of a table style as `tableStyles.xml` writes it */
const styleEl = (n: string, c: XEl[] = [], a: Record<string, string> = {}): XEl => ({ n, a, c, t: '' })
const themeColor = (val: string, tint?: string) => styleEl('schemeClr', tint ? [styleEl('tint', [], { val: tint })] : [], { val })
const styleLine = (val: string, w: string) => styleEl('ln', [styleEl('solidFill', [themeColor(val)])], { w })

/** how Excel sets the text of a shape that says nothing of it: 11 pt in the theme's minor font, in its dark color */
const SHEET_TEXT: XEl = styleEl('defaultTextStyle', [styleEl('defPPr', [styleEl('defRPr', [styleEl('solidFill', [styleEl('schemeClr', [], { val: 'tx1' })]), styleEl('latin', [], { typeface: '+mn-lt' })], { sz: '1100' })])])

/** PowerPoint's "No Style, No Grid" and "No Style, Table Grid", as a `tableStyles.xml` would define them */
function plainTableStyle(id: string): XEl | undefined {
  if (id === NO_STYLE_NO_GRID) return styleEl('tblStyle')
  if (id !== NO_STYLE_TABLE_GRID) return undefined
  const sides = ['left', 'right', 'top', 'bottom', 'insideH', 'insideV'].map((s) => styleEl(s, [styleLine('tx1', '12700')]))
  return styleEl('tblStyle', [styleEl('wholeTbl', [styleEl('tcStyle', [styleEl('tcBdr', sides)])])])
}

/** PowerPoint's default, "Medium Style 2 – Accent 1", for a style the file does not define */
const DEFAULT_TABLE_STYLE: XEl = (() => {
  const fill = (tint?: string) => styleEl('fill', [styleEl('solidFill', [themeColor('accent1', tint)])])
  const part = (name: string, text: XEl | undefined, cells: XEl[]) => styleEl(name, [...(text ? [text] : []), styleEl('tcStyle', cells)])
  const strong = styleEl('tcTxStyle', [themeColor('lt1')], { b: 'on' })
  const sides = ['left', 'right', 'top', 'bottom', 'insideH', 'insideV'].map((s) => styleEl(s, [styleLine('lt1', '12700')]))
  const under = (side: string) => styleEl('tcBdr', [styleEl(side, [styleLine('lt1', '38100')])])
  return styleEl('tblStyle', [
    part('wholeTbl', styleEl('tcTxStyle', [themeColor('dk1')]), [styleEl('tcBdr', sides), fill('20000')]),
    part('band1H', undefined, [fill('40000')]),
    part('band1V', undefined, [fill('40000')]),
    part('lastCol', strong, [fill()]),
    part('firstCol', strong, [fill()]),
    part('lastRow', strong, [under('top'), fill()]),
    part('firstRow', strong, [under('bottom'), fill()]),
  ])
})()

/** custGeom: one SVG path (box-local px) for each `a:path`, with its own size, fill and outline. */
function customPaths(def: GeomDef, box: Box): GeomPath[] | undefined {
  const out = geomPaths(def, box.w, box.h)
  return out.length ? out : undefined
}
