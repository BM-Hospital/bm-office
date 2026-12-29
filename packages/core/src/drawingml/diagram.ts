/**
 * SmartArt is shown as the drawing PowerPoint and Word save beside its data: the shapes it was last laid out as
 * (`dsp:drawing`), in EMU of the frame's own space. The data part names it (`dsp:dataModelExt relId`), by the id the
 * part that shows the diagram (a slide, a document) has for it.
 */
import { COLOR_TAGS } from '../graphics/color'
import { hash128, hexOf } from '../utils/hash'
import { SKIP_EXT, type OpcPackage, type Rels } from '../archive/opc'
import { el, getAttr, isNode, kidOf, kidsOf, local, type RNode } from '../xml/raw'
import { decodeXml, kid, kids, parseXml, type XEl } from '../xml/parser'

export interface DiagramDrawing {
  /** the drawing part */
  path: string
  /** its pictures and links are named by its own relationships */
  rels: Rels
  /** the shapes and groups of its tree, nothing else: no frame, so no diagram within a diagram */
  tree: XEl
  shapes: number
  /** the bytes of its part, or what its ZIP entry says if that is more: what drawing it costs */
  size: number
  /** of its XML: tells a drawing from the one laid out after it */
  hash: string
  /** by the `modelId` of a shape: the style label its point of the data has, and which of how many it is under it */
  labels: Map<string, { name: string; i: number; n: number }>
}

/** by style label: the colors its text goes through, and how (`meth`) */
export type DiagramColors = Map<string, { meth: string; list: XEl[] }>

/** what one place of a diagram shows */
export interface ShownDiagram {
  drawing: DiagramDrawing
  colors: DiagramColors | undefined
}

/** a drawing, its data or its colors past these is not read: PowerPoint's are a few hundred kilobytes at most */
const MAX_DRAWING = 4 << 20
const MAX_DATA = 8 << 20
const MAX_SHAPES = 2000
const MAX_GROUPS = 16
/** the transforms of one listed color that are followed */
const MAX_MODS = 16

const sizeOf = (pkg: OpcPackage, part: string) => {
  const d = pkg.changed(part)
  return typeof d === 'string' || d instanceof Uint8Array ? d.length : (pkg.zip.get(part)?.size ?? 0)
}

/** one for a slide, or for one reading of a document's text: many places may show one drawing, and each pays for it */
export function diagramBudget(shapes: number, size: number) {
  return {
    /** whether a place may still show a drawing of `bytes` */
    fits: (bytes: number): boolean => shapes > 0 && bytes <= size,
    pay(d: { shapes: number; size: number }): boolean {
      if (d.shapes > shapes || d.size > size) return false
      shapes -= d.shapes
      size -= d.size
      return true
    },
  }
}
export type DiagramBudget = ReturnType<typeof diagramBudget>

/**
 * The parts of the diagrams of a slide, or of a document: each is read once however many places name it, and all of
 * them together within one allowance of bytes (many parts may be named, each of them large).
 */
export class DiagramParts {
  private room = 32 << 20
  private readonly models = new Map<string, Promise<{ drawingId: string | undefined; labels: DiagramDrawing['labels'] } | undefined>>()
  private readonly drawings = new Map<string, Promise<Omit<DiagramDrawing, 'labels'> | undefined>>()
  private readonly lists = new Map<string, Promise<DiagramColors | undefined>>()

  constructor(private readonly pkg: OpcPackage) {}

  private once<T>(cache: Map<string, Promise<T | undefined>>, part: string, max: number, what: string, parse: (xml: string, size: number) => Promise<T | undefined>): Promise<T | undefined> {
    let got = cache.get(part)
    if (!got) {
      got = this.read(part, max)
        .then((r) => r && parse(r.xml, r.size))
        .catch((e: Error) => {
          console.warn(`[office-engine] diagram ${what} not read:`, e.message)
          return undefined
        })
      cache.set(part, got)
    }
    return got
  }

  /**
   * The XML of a part and what it costs, when it is within `max` and what is left of the allowance. The size a ZIP
   * entry announces is only what its author wrote: the bytes are counted as they unpack, reading stops past the
   * limit, and the larger of the two numbers is charged, for what was refused too.
   */
  private async read(part: string, max: number): Promise<{ xml: string; size: number } | undefined> {
    if (!this.pkg.has(part)) return undefined
    const said = sizeOf(this.pkg, part)
    const most = Math.min(max, this.room)
    if (said > most) return undefined
    // (a part set in this session is what it says)
    if (this.pkg.changed(part) !== undefined) {
      this.room -= said
      return { xml: await this.pkg.text(part), size: said }
    }
    const reader = (await this.pkg.zip.stream(part)).getReader()
    const chunks: Uint8Array[] = []
    let length = 0
    try {
      while (length <= most) {
        const { done, value } = await reader.read()
        if (done) break
        chunks.push(value)
        length += value.length
      }
    } finally {
      // (what was unpacked before an error too: many damaged parts are as much work as whole ones)
      this.room -= Math.min(Math.max(said, length), this.room)
    }
    if (length > most) {
      await reader.cancel()
      return undefined
    }
    const bytes = new Uint8Array(length)
    let at = 0
    for (const c of chunks) bytes.set(c, at), (at += c.length)
    return { xml: decodeXml(bytes), size: Math.max(said, length) }
  }

  /**
   * The saved drawing of the diagram whose data is `data`, shown by the part that has `rels`. None where the data names
   * none (PowerPoint 2007, other writers), or what it names is not there, not a drawing, too large or empty; with a
   * `budget`, a drawing that is past what is left of it is not read.
   */
  async drawing(rels: Rels, data: string, budget?: DiagramBudget): Promise<DiagramDrawing | undefined> {
    const model = await this.once(this.models, data, MAX_DATA, 'data', async (xml) => {
      // (parsed with its extension lists, where the drawing is named)
      const root = parseXml(xml)
      const labels: DiagramDrawing['labels'] = new Map()
      const points = kids(kid(root, 'ptLst'), 'pt')
      // a point given a style of its own (`dgm:style`, on it or on the one that presents it) keeps the drawing's
      // reference: that is the style's, and the colors part's list would undo the choice
      const styled = new Set(points.filter((pt) => kid(pt, 'style')?.c.length).map((pt) => pt.a.modelId))
      for (const pt of points) {
        const pr = kid(pt, 'prSet')
        const name = pr?.a.presStyleLbl
        if (pt.a.modelId && name && !styled.has(pt.a.modelId) && !styled.has(pr.a.presAssocID)) labels.set(pt.a.modelId, { name, i: Number(pr.a.presStyleIdx) || 0, n: Number(pr.a.presStyleCnt) || 0 })
      }
      return { drawingId: kids(kid(root, 'extLst'), 'ext').map((e) => kid(e, 'dataModelExt')?.a.relId).find(Boolean), labels }
    })
    const rel = model?.drawingId ? rels.get(model.drawingId) : undefined
    if (!model || !rel || rel.external || !rel.type.endsWith('/diagramDrawing')) return undefined
    if (budget && this.pkg.has(rel.target) && !budget.fits(sizeOf(this.pkg, rel.target))) return undefined
    const drawing = await this.once(this.drawings, rel.target, MAX_DRAWING, 'drawing', async (text, size) => {
      let shapes = 0
      const only = (tree: XEl, depth: number): XEl => ({
        ...tree,
        c: tree.c.flatMap((c) => {
          if (c.n === 'sp') return ++shapes <= MAX_SHAPES ? [c] : []
          if (c.n === 'grpSp') return depth < MAX_GROUPS ? [only(c, depth + 1)] : []
          return c.n === 'nvGrpSpPr' || c.n === 'grpSpPr' ? [c] : []
        }),
      })
      const spTree = kid(parseXml(text, SKIP_EXT, undefined, true), 'spTree')
      if (!spTree) return undefined
      const tree = only(spTree, 0)
      if (!shapes || shapes > MAX_SHAPES) return undefined
      return { path: rel.target, rels: await this.pkg.rels(rel.target), tree, shapes, size, hash: hexOf(hash128(text), 16) }
    })
    return drawing && { ...drawing, labels: model.labels }
  }

  private colors(part: string): Promise<DiagramColors | undefined> {
    return this.once(this.lists, part, MAX_DRAWING, 'colors', async (xml) => {
      const out: DiagramColors = new Map()
      for (const l of kids(parseXml(xml), 'styleLbl')) {
        const lst = kid(l, 'txFillClrLst')
        const list = lst?.c.filter((c) => COLOR_TAGS.has(c.n)).map((c) => (c.c.length > MAX_MODS ? { ...c, c: c.c.slice(0, MAX_MODS) } : c))
        // (the schema's default is "span")
        if (l.a.name && list?.length) out.set(l.a.name, { meth: lst!.a.meth ?? 'span', list })
      }
      return out
    })
  }

  /** what a place shows, when `budget` lets it show it: nothing more is read for one that it refuses */
  async place(budget: DiagramBudget, rels: Rels, data: string, colors: string | undefined): Promise<ShownDiagram | undefined> {
    // (no drawing is empty)
    if (!budget.fits(1)) return undefined
    const drawing = await this.drawing(rels, data, budget)
    if (!drawing || !budget.pay(drawing)) return undefined
    return { drawing, colors: colors ? await this.colors(colors) : undefined }
  }
}

/**
 * The frames of diagrams that the XML of a part names, in the order of the text: the ids of their data and colors
 * relationships. (A document's text is converted as it is read, and waits for no part: they are read before.)
 */
export function diagramFrames(xml: string): { dm: string; cs: string | undefined }[] {
  const id = (attrs: string, name: string) => new RegExp(`(?:^|\\s)[\\w.-]+:${name}\\s*=\\s*["']([^"']*)["']`).exec(attrs)?.[1]
  return [...xml.matchAll(/<(?:[\w.-]+:)?relIds\b([^<>]*)>/g)].flatMap(([, attrs]) => {
    const dm = id(attrs, 'dm')
    return dm ? [{ dm, cs: id(attrs, 'cs') }] : []
  })
}

// ---------------------------------------------------------------- the colors of the text
//
// A shape of the drawing has its fill and line written on it, and for its text only the reference of the quick style
// (`dsp:style/a:fontRef`, white in most of them). The color the text has is the colors part's (`r:cs`), in the list of
// the shape's style label: black in the outlined styles, where the reference would give white on white.

/**
 * The color of the text of the drawing's shape `id`: two colors of its label's list and how far it is from the first
 * to the second (one color but for "span", which spreads the list over the label's shapes; "cycle" goes to the end of
 * the list and back, "repeat" starts it again).
 */
export function labelColor(drawing: DiagramDrawing, colors: DiagramColors | undefined, id: string | undefined): [XEl, XEl, number] | undefined {
  const at = id ? drawing.labels.get(id) : undefined
  const lst = at && colors?.get(at.name)
  if (!lst) return undefined
  const { list, meth } = lst
  const last = list.length - 1
  const i = Math.max(0, Math.trunc(at.i))
  let k = 0
  if (meth === 'repeat') k = i % list.length
  else if (meth === 'cycle') k = last && last - Math.abs((i % (2 * last)) - last)
  else if (at.n > 1) k = (Math.min(i, at.n - 1) * last) / (at.n - 1)
  return [list[Math.floor(k)], list[Math.ceil(k)], k % 1]
}

// ---------------------------------------------------------------- the size a drawing was laid out for
//
// The drawing does not say for what size of frame it was made, and a resize changes the frame only (PowerPoint then
// lays the diagram out anew, this editor cannot). So the first resize notes the size on the frame, with the drawing it
// is true of: PowerPoint passes over an extension it does not know, and one of another drawing says nothing.

export const DRAWN_NS = 'https://github.com/p10node/office-engine/diagram'
const DRAWN_URI = '{7C1E3B52-9A0D-4E6B-8F2A-5D4C0B9E6A31}'

const drawnExts = (frame: RNode) => kidsOf(kidOf(kidOf(kidOf(frame, 'nvGraphicFramePr'), 'nvPr'), 'extLst'), 'ext').filter((e) => getAttr(e, 'uri') === DRAWN_URI)

/** the size in EMU the frame says `drawing` was laid out for */
export function drawnSize(frame: RNode, drawing: DiagramDrawing): { cx: number; cy: number } | undefined {
  const at = drawnExts(frame).flatMap((e) => kidsOf(e, 'drawnAt')).find((n) => getAttr(n, 'drawing') === drawing.hash)
  const cx = Number(at && getAttr(at, 'cx'))
  const cy = Number(at && getAttr(at, 'cy'))
  return cx > 0 && cy > 0 ? { cx, cy } : undefined
}

/** the `r:dm` of the graphic frame's diagram: the relationship to its data */
function dataId(frame: RNode): string | undefined {
  const ids = kidOf(kidOf(kidOf(frame, 'graphic'), 'graphicData'), 'relIds')
  return ids ? /(?:^|\s)[\w.-]+:dm\s*=\s*["']([^"']*)["']/.exec(ids.a)?.[1] : undefined
}

/**
 * Before the frame of `path` is given the size `cx` × `cy` (EMU): where it shows a diagram's drawing and nothing on it
 * says yet what size that was made for, the size it has now is noted.
 */
export async function keepDrawnSize(pkg: OpcPackage, path: string, frame: RNode, cx: string, cy: string): Promise<void> {
  const id = dataId(frame)
  const ext = kidOf(kidOf(frame, 'xfrm'), 'ext')
  const was = { cx: getAttr(ext ?? frame, 'cx'), cy: getAttr(ext ?? frame, 'cy') }
  if (!id || !was.cx || !was.cy || (was.cx === cx && was.cy === cy)) return
  const rels = await pkg.rels(path)
  const data = rels.get(id)
  const drawing = data && !data.external ? await new DiagramParts(pkg).drawing(rels, data.target) : undefined
  if (!drawing || drawnSize(frame, drawing)) return
  const nv = kidOf(frame, 'nvGraphicFramePr')
  const nvPr = kidOf(nv, 'nvPr')
  if (!nvPr) return
  const P = nvPr.q.slice(0, nvPr.q.length - local(nvPr.q).length)
  let list = kidOf(nvPr, 'extLst')
  if (!list) {
    list = el(P + 'extLst')
    nvPr.c.push(list)
  }
  // (one of an earlier drawing goes)
  const old = new Set(drawnExts(frame))
  list.c = list.c.filter((c) => !(isNode(c) && old.has(c)))
  list.c.push(el(P + 'ext', { uri: DRAWN_URI }, [el('oe:drawnAt', { 'xmlns:oe': DRAWN_NS, cx: was.cx, cy: was.cy, drawing: drawing.hash })]))
  list.self = false
  nvPr.self = false
}
