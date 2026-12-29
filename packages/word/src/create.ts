import type { Fresh } from './blank'
import { officeHex } from 'bm-office-core/graphics/color'
import { dict } from 'bm-office-core/utils/dict'
import { codeStyleName, HIGHLIGHT } from './styles'
import type { RunSet, TexMath } from './types'
import { addDocProps } from 'bm-office-core/ooxml/properties'
import { M_NS, MC_NS, mathOmml, OE_NS } from './math/omml'
import { OoxmlPack, PKG_REL_NS as PKG_REL, REL_NS as REL, XML_HEAD as XML } from 'bm-office-core/ooxml/package'
import { escAttr, escText } from 'bm-office-core/xml/raw'
import { safeHref } from 'bm-office-core/utils/url'

const WML_CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml'
const DOCX_MIME = `${WML_CT}.document`

// ---------------------------------------------------------------- text / Markdown → DOCX

export interface ImportRun {
  text: string
  set?: RunSet
  href?: string
  /** a TeX formula (written as an equation; `text` is not used) */
  math?: TexMath
  /** a picture in the line (`text` is not used) */
  picture?: ImportPicture
  /** a run of a Markdown file: the mark of the constructs it shows (see `Run.mk` of markdown/held) */
  mk?: string
  /** the text is what stands for a picture that is not in the document: see docx/away.ts */
  away?: { at: string; alt?: string; linked?: boolean }
}

/** a PNG / JPEG / GIF / BMP / WebP picture, in the line of text */
export interface ImportPicture {
  /** its bytes: pictures of one array (the same object: equal bytes are not looked for) share a part of the document */
  data: Uint8Array
  /** its file extension: 'png', 'jpeg', 'gif', 'bmp', 'webp' */
  ext: string
  /** size in px (1/96 in) */
  w: number
  h: number
  alt?: string
}

/** a table: rows of cells, each holding paragraphs */
export interface ImportTable {
  rows: ImportCell[][]
  /** hairlines around and between the cells (else none) */
  borders?: boolean
  /** each column's share of the text width (they add up to 1), else columns of one width */
  widths?: number[]
}

export interface ImportCell {
  paras: ImportPara[]
  colSpan?: number
  rowSpan?: number
  /** background, '#rrggbb' */
  fill?: string
}

/** a picture of its own paragraph: an SVG drawing (diagrams) */
export interface ImportImage {
  svg: string
  /** size in px (1/96 in) */
  w: number
  h: number
  alt?: string
}

export interface ImportPara {
  runs: ImportRun[]
  /** the look of its line where it holds no text */
  mark?: RunSet
  /** heading level 1-6 */
  heading?: number
  list?: 'bullet' | 'number'
  /** nesting of the list item (0: first level) */
  level?: number
  /** a numbered list that does not count from 1: the number of its first item */
  start?: number
  /** the list the item is one of, when that is known: its items are numbered together, whatever stands between them */
  listId?: object
  align?: 'left' | 'center' | 'right' | 'justify'
  /** block quotes around it: a bar at its left, which says how many */
  quote?: number
  /** how deep in list items a paragraph that is no item itself is (a second paragraph or a code block of one) */
  indent?: number
  image?: ImportImage
  /** a table in place of the paragraph (`runs` is not used) */
  table?: ImportTable
  /** a hairline under the paragraph */
  rule?: boolean
  /** space after the paragraph in pt (else the document's 8 pt) */
  after?: number
  /**
   * A code block, in this language ('' for none): written in a "Source Code" paragraph style named after it, which
   * the reader turns back into `Paragraph.code` (see codeStyleName)
   */
  code?: string
}

export interface DocxOptions {
  /** Letter landscape instead of portrait */
  landscape?: boolean
  /** a new document, not one made of a file: its paper, its language, its settings and properties (see blank.ts) */
  fresh?: Fresh
  /** the room its tables and pictures are made for, px (else that of a Letter page): text to stand in another document */
  area?: { w: number; h: number }
}

/** One paragraph per line. */
export function textToParas(text: string): ImportPara[] {
  return text
    .replace(/^﻿/, '')
    // (a form feed ends a line as well: the words of two pages are not one; one beside a line break adds no line)
    .split(/\r\n|\r|\n|\f(?:\r\n|\r|\n)?/)
    .map((line) => ({ runs: line ? [{ text: line }] : [] }))
}

const HL_NAME: Record<string, string> = dict(Object.fromEntries(Object.entries(HIGHLIGHT).map(([k, v]) => [v, k])))

function rPrXml(set: RunSet = {}, mk?: string, away?: ImportRun['away']): string {
  let x = ''
  if (set.font) x += `<w:rFonts w:ascii="${escAttr(set.font)}" w:hAnsi="${escAttr(set.font)}" w:eastAsia="${escAttr(set.font)}" w:cs="${escAttr(set.font)}"/>`
  // (said to be off too: in a heading, whose style has them, a run of a web page may be neither)
  if (set.b) x += '<w:b/>'
  else if (set.b === false) x += '<w:b w:val="0"/>'
  if (set.i) x += '<w:i/>'
  else if (set.i === false) x += '<w:i w:val="0"/>'
  if (set.strike) x += '<w:strike/>'
  const color = officeHex(set.color)
  if (color) x += `<w:color w:val="${color}"/>`
  if (set.sz) x += `<w:sz w:val="${Math.round(set.sz * 2)}"/><w:szCs w:val="${Math.round(set.sz * 2)}"/>`
  const hl = set.hl ? HL_NAME[set.hl.toLowerCase()] : undefined
  if (hl) x += `<w:highlight w:val="${hl}"/>`
  if (set.u && set.u !== 'none') x += `<w:u w:val="${set.u}"/>`
  const fill = hl ? undefined : officeHex(set.hl)
  if (fill) x += `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`
  if (set.va) x += `<w:vertAlign w:val="${set.va === 'sup' ? 'superscript' : set.va === 'sub' ? 'subscript' : 'baseline'}"/>`
  if (mk) x += `<oe:mdMark v="${escAttr(mk)}"/>`
  if (away) x += mdPicXml(away)
  return x ? `<w:rPr>${x}</w:rPr>` : ''
}

/**
 * What says, in the run properties of a picture's words, that the editor shows a picture: its address, its alt text,
 * and whether the link around the words is one of its own (else it is the picture's address).
 */
export const mdPicXml = (p: { at: string; alt?: string; linked?: boolean }): string =>
  `<oe:mdPic u="${escAttr(p.at)}"${p.alt ? ` a="${escAttr(p.alt)}"` : ''}${p.linked ? ' l="1"' : ''}/>`

function runXml(r: ImportRun): string {
  if (r.math) return mathOmml(r.math)
  let body = ''
  for (const piece of r.text.split(/(\t|\n)/)) {
    if (!piece) continue
    if (piece === '\t') body += '<w:tab/>'
    else if (piece === '\n') body += '<w:br/>'
    else body += `<w:t xml:space="preserve">${escText(piece)}</w:t>`
  }
  return body ? `<w:r>${rPrXml(r.set, r.mk, r.away)}${body}</w:r>` : ''
}

/** what the style of a heading of this level (1-6) gives all its text: what a run of it need not say */
export const headingLook = (level: number) => ({ b: level >= 1 && level <= 4, i: level >= 5 })

/** what a heading of level `n` looks like without anything said of its text */
export const headingRun = (n: number) => ({ ...headingLook(n), sz: [20, 16, 14, 12, 11, 11][n - 1], color: n <= 2 ? '1F3864' : '2F5496' })

function headingStyles(): string {
  let x = ''
  ;[1, 2, 3, 4, 5, 6].map((n) => headingRun(n).sz).forEach((sz, k) => {
    const n = k + 1
    x +=
      `<w:style w:type="paragraph" w:styleId="Heading${n}"><w:name w:val="heading ${n}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:qFormat/>` +
      `<w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="${n <= 2 ? 360 : 240}" w:after="${n <= 2 ? 120 : 80}"/><w:outlineLvl w:val="${k}"/></w:pPr>` +
      `<w:rPr>${headingLook(n).b ? '<w:b/>' : ''}${headingLook(n).i ? '<w:i/>' : ''}<w:color w:val="${headingRun(n).color}"/><w:sz w:val="${sz * 2}"/><w:szCs w:val="${sz * 2}"/></w:rPr></w:style>`
  })
  return x
}

/** a list of the text: the level of its first item and what that counts from; `more`: the other levels it has items at */
interface ListNum {
  kind: 'bullet' | 'number'
  start?: number
  level?: number
  more?: number[]
  /** it goes on after another list counted there: with a definition of its own, as the lists of one count together */
  own?: boolean
}

function numberingXml(nums: ListNum[]): string {
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
  const BULLETS = ['•', '◦', '▪']
  const FORMATS = ['decimal', 'lowerLetter', 'lowerRoman']
  const lvls = (kind: 'bullet' | 'number') =>
    Array.from({ length: 9 }, (_, l) => {
      const fmt = kind === 'bullet' ? 'bullet' : FORMATS[l % 3]
      const text = kind === 'bullet' ? BULLETS[l % 3] : `%${l + 1}.`
      const font = kind === 'bullet' ? '<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/></w:rPr>' : ''
      return `<w:lvl w:ilvl="${l}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${720 * (l + 1)}" w:hanging="360"/></w:pPr>${font}</w:lvl>`
    }).join('')
  let x = `${XML}<w:numbering xmlns:w="${W}">`
  x += `<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="hybridMultilevel"/>${lvls('bullet')}</w:abstractNum>`
  x += `<w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="hybridMultilevel"/>${lvls('number')}</w:abstractNum>`
  let own = 1
  for (const n of nums) if (n.own) x += `<w:abstractNum w:abstractNumId="${++own}"><w:multiLevelType w:val="hybridMultilevel"/>${lvls('number')}</w:abstractNum>`
  own = 1
  // one instance per list, numbered lists restart at 1
  nums.forEach(({ kind, start, level = 0, more = [], own: apart }, k) => {
    x += `<w:num w:numId="${k + 1}"><w:abstractNumId w:val="${kind === 'bullet' ? 0 : apart ? ++own : 1}"/>`
    if (kind === 'number') for (const l of [level, ...more].sort()) x += `<w:lvlOverride w:ilvl="${l}"><w:startOverride w:val="${l === level ? (start ?? 1) : 1}"/></w:lvlOverride>`
    x += '</w:num>'
  })
  return x + '</w:numbering>'
}

const EMU_PX = 9525

/** an inline picture scaled down to fit `maxW` × `maxH` px; `name`: what it is called in the document ("Diagram", "Picture") and its file */
function drawingXml(img: { w: number; h: number; alt?: string }, rid: string, id: number, maxW: number, maxH: number, name = 'Diagram', file = `diagram${id}.svg`): string {
  const scale = Math.min(1, maxW / img.w, maxH / img.h)
  const cx = Math.max(1, Math.round(img.w * scale * EMU_PX))
  const cy = Math.max(1, Math.round(img.h * scale * EMU_PX))
  const A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
  const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture'
  const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
  const descr = img.alt ? ` descr="${escAttr(img.alt)}"` : ''
  return (
    `<w:r><w:drawing><wp:inline xmlns:wp="${WP}" distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>` +
    `<wp:docPr id="${id}" name="${name} ${id}"${descr}/><wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="${A}" noChangeAspect="1"/></wp:cNvGraphicFramePr>` +
    `<a:graphic xmlns:a="${A}"><a:graphicData uri="${PIC}"><pic:pic xmlns:pic="${PIC}"><pic:nvPicPr><pic:cNvPr id="${id}" name="${escAttr(file)}"${descr}/><pic:cNvPicPr/></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
  )
}

/**
 * The paragraph styles of code blocks: "Source Code" (a code font, no proofing), and one based on it per language,
 * named after it. The colors of the code are not in the document: they are drawn from the language when shown.
 */
function codeStylesXml(ids: Map<string, string>): string {
  if (!ids.size) return ''
  const font = 'Courier New'
  let x =
    `<w:style w:type="paragraph" w:customStyle="1" w:styleId="SourceCode"><w:name w:val="${codeStyleName('')}"/><w:basedOn w:val="Normal"/><w:uiPriority w:val="99"/>` +
    `<w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:eastAsia="${font}" w:cs="${font}"/><w:noProof/></w:rPr></w:style>`
  for (const [lang, id] of ids) {
    if (lang) x += `<w:style w:type="paragraph" w:customStyle="1" w:styleId="${escAttr(id)}"><w:name w:val="${escAttr(codeStyleName(lang))}"/><w:basedOn w:val="SourceCode"/><w:uiPriority w:val="99"/></w:style>`
  }
  return x
}

const PICTURE_TYPES: Record<string, string> = { svg: 'image/svg+xml', png: 'image/png', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp' }

/** twentieths of a point in a px */
const TW_PX = 15

/** The body of a document built from paragraphs, and the links, pictures, lists and code styles it refers to. */
class BodyWriter {
  readonly links: string[] = []
  /** pictures (diagrams as SVG text, pictures as bytes): their part names and data */
  readonly media: { name: string; data: string | Uint8Array }[] = []
  /** the pictures that have a part, and its number: one used many times is written once */
  private readonly parts = new Map<Uint8Array, number>()
  /** the drawings written: each has an id of its own, also two of one picture */
  private drawings = 0
  readonly nums: ListNum[] = []
  /** the numbered list that counted last at each level, and when; when each list did */
  private countedAt: { num: number; turn: number }[] = []
  private turns = new Map<number, number>()
  private turn = 0
  /** the number (w:numId) of each list that says which items are its own */
  private readonly listNums = new Map<object, number>()
  /** code paragraph styles by language: their ids */
  readonly codeIds = new Map<string, string>()
  /** an equation was written (the document declares Office Math) */
  math = false

  /** `areaW` × `areaH`: the text area in px; `rels`: false for a body put in another document (no links, pictures or lists, which need its parts) */
  constructor(private areaW: number, private areaH: number, private rels = true) {}

  private codeId(lang: string) {
    let id = this.codeIds.get(lang)
    if (id === undefined) {
      // "SourceCode" is the style of code in no language, the others are based on it
      const base = 'SourceCode' + (lang ? lang.replace(/[^A-Za-z0-9]/g, '').replace(/^[a-z]/, (c) => c.toUpperCase()) || 'Lang' : '')
      const taken = new Set([...this.codeIds.values(), ...(lang ? ['SourceCode'] : [])])
      id = base
      for (let k = 2; taken.has(id); k++) id = base + k
      this.codeIds.set(lang, id)
    }
    return id
  }

  /** told of each `<w:p>` written, in order: the paragraph it is of, null for one the layout of a table needs */
  onPara?: (p: ImportPara | null) => void

  /** an item of the numbered list `num` at `level` (see `ListNum`) */
  private counts(num: number, level: number) {
    const n = this.nums[num - 1]
    const last = this.turns.get(num)
    if (level !== (n.level ?? 0) && !n.more?.includes(level)) (n.more ??= []).push(level)
    if (last !== undefined && this.countedAt.some((x, l) => l <= level && x.num !== num && x.turn > last)) n.own = true
    this.turns.set(num, ++this.turn)
    this.countedAt[level] = { num, turn: this.turn }
  }

  /** paragraphs and tables; `width`: the px they are laid out in (a table cell's) */
  blocks(paras: ImportPara[], width = this.areaW): string {
    let prevList: 'bullet' | 'number' | undefined
    let prevNum = 0
    let body = ''
    let table = false
    for (const p of paras) {
      if (p.table) {
        // (a table of no rows is none: Word refuses one; two tables in a row are kept apart, or Word makes them one)
        if (!p.table.rows.length) continue
        if (table) {
          this.onPara?.(null)
          body += '<w:p><w:pPr><w:spacing w:after="0" w:line="120" w:lineRule="exact"/></w:pPr></w:p>'
        }
        body += this.table(p.table, width)
        prevList = undefined
        table = true
        continue
      }
      table = false
      this.onPara?.(p)
      let pPr = ''
      const list = this.rels ? p.list : undefined
      if (p.code !== undefined) pPr += `<w:pStyle w:val="${this.codeId(p.code)}"/>`
      else if (p.heading && p.heading >= 1 && p.heading <= 6) pPr += `<w:pStyle w:val="Heading${p.heading}"/>`
      else if (list) pPr += '<w:pStyle w:val="ListParagraph"/>'
      if (list) {
        const level = Math.max(0, Math.min(8, p.level ?? 0))
        // (bullets count nothing: those of one look share a number as long as they follow each other)
        const own = list === 'number' ? p.listId : undefined
        let num = own ? this.listNums.get(own) : list === prevList ? prevNum : undefined
        if (num === undefined || p.start !== undefined) {
          num = this.nums.push({ kind: list, ...(p.start !== undefined && list === 'number' ? { start: p.start } : {}), ...(level ? { level } : {}) })
          if (own) this.listNums.set(own, num)
        }
        prevNum = num
        if (list === 'number') this.counts(num, level)
        pPr += `<w:numPr><w:ilvl w:val="${level}"/><w:numId w:val="${num}"/></w:numPr>`
      }
      prevList = list
      // (a quote within a quote has two bars; the space after the bar says how deep it is to whoever reads it back)
      const quote = p.quote ? `<w:left w:val="${p.quote > 1 ? 'double' : 'single'}" w:sz="${p.quote > 1 ? 36 : 18}" w:space="${Math.min(31, 6 + p.quote)}" w:color="BFBFBF"/>` : ''
      const rule = p.rule ? '<w:bottom w:val="single" w:sz="4" w:space="4" w:color="BFBFBF"/>' : ''
      if (quote || rule) pPr += `<w:pBdr>${quote}${rule}</w:pBdr>`
      if (p.after !== undefined) pPr += `<w:spacing w:after="${Math.round(p.after * 20)}"/>`
      // (a quote's text stands a step to the right of what is around it; an item's own indent comes from its list)
      const step = list ? 0 : (p.indent ?? 0) * 720 + (p.quote ?? 0) * 360
      if (step) pPr += `<w:ind w:left="${step}"/>`
      if (p.align) pPr += `<w:jc w:val="${p.align === 'justify' ? 'both' : p.align}"/>`
      if (p.mark) pPr += rPrXml(p.mark)
      let runs = ''
      if (p.image && this.rels) {
        this.media.push({ name: `diagram${this.media.length + 1}.svg`, data: p.image.svg })
        runs += drawingXml(p.image, `rIdM${this.media.length}`, ++this.drawings, width, this.areaH)
      }
      for (let i = 0; i < p.runs.length; ) {
        const href = this.rels ? p.runs[i].href : undefined
        if (!href) {
          runs += this.run(p.runs[i++], width)
          continue
        }
        let inner = ''
        while (i < p.runs.length && p.runs[i].href === href) inner += this.run(p.runs[i++], width)
        if (!safeHref(href)) runs += inner
        else {
          this.links.push(href)
          runs += `<w:hyperlink r:id="rIdL${this.links.length}" w:history="1">${inner}</w:hyperlink>`
        }
      }
      body += `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`
    }
    return body
  }

  private run(r: ImportRun, width: number): string {
    if (r.math) {
      // (a body for another document has no Office Math namespace: its TeX as text)
      if (!this.rels) return runXml({ text: r.math.delim + r.math.tex + r.math.delim, set: r.set })
      this.math = true
    }
    const pic = r.picture
    if (!pic) return runXml(r)
    if (!this.rels || !PICTURE_TYPES[pic.ext] || !(pic.w > 0) || !(pic.h > 0)) return ''
    let n = this.parts.get(pic.data)
    if (n === undefined) {
      n = this.media.push({ name: `image${this.media.length + 1}.${pic.ext}`, data: pic.data })
      this.parts.set(pic.data, n)
    }
    return drawingXml(pic, `rIdM${n}`, ++this.drawings, width, this.areaH, 'Picture', this.media[n - 1].name)
  }

  /** a table filling `width` px: its cells laid out on a grid (spans merge grid cells) */
  private table(t: ImportTable, width: number): string {
    // the grid: where each cell starts, past the cells of rows above that span down into the row
    const below: number[] = []
    // (which cell each grid column is under, while one spans down into it)
    const owner: (ImportCell | undefined)[] = []
    const placed = t.rows.map((row) => {
      const out: { cell: ImportCell | null; col: number; span: number }[] = []
      let col = 0
      const skipMerged = () => {
        while ((below[col] ?? 0) > 0) {
          // one continuation as wide as the cell it continues: Word merges down only cells of the same span
          let span = 1
          while ((below[col + span] ?? 0) > 0 && owner[col + span] === owner[col]) span++
          out.push({ cell: null, col, span })
          for (let k = 0; k < span; k++) below[col + k]--
          col += span
        }
      }
      for (const cell of row) {
        skipMerged()
        const span = Math.max(1, Math.min(64, cell.colSpan ?? 1))
        out.push({ cell, col, span })
        for (let k = 0; k < span; k++) {
          below[col + k] = Math.max(0, Math.min(1000, cell.rowSpan ?? 1) - 1)
          owner[col + k] = cell
        }
        col += span
      }
      skipMerged()
      return out
    })
    const cols = Math.max(1, ...placed.map((r) => r.reduce((n, c) => Math.max(n, c.col + c.span), 0)))
    const total = Math.round(width * TW_PX)
    const shares = t.widths?.length === cols ? t.widths : Array.from({ length: cols }, () => 1 / cols)
    const grid = shares.map((f) => Math.max(1, Math.round(f * total)))
    const line = t.borders ? 'w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"' : 'w:val="nil"'
    const borders = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((side) => `<w:${side} ${line}/>`).join('')
    let x = `<w:tbl><w:tblPr><w:tblW w:w="${total}" w:type="dxa"/><w:tblBorders>${borders}</w:tblBorders><w:tblLayout w:type="fixed"/><w:tblLook w:val="0000"/></w:tblPr>`
    x += `<w:tblGrid>${grid.map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>`
    placed.forEach((row, r) => {
      x += '<w:tr>'
      let end = 0
      for (const { cell, col, span } of row) {
        const w = grid.slice(col, col + span).reduce((a, b) => a + b, 0)
        let tcPr = `<w:tcW w:w="${w}" w:type="dxa"/>${span > 1 ? `<w:gridSpan w:val="${span}"/>` : ''}`
        // a cell of a row above, spanning down: its continuation
        if (!cell) {
          this.onPara?.(null)
          x += `<w:tc><w:tcPr>${tcPr}<w:vMerge/></w:tcPr><w:p/></w:tc>`
        } else {
          if ((cell.rowSpan ?? 1) > 1 && r + 1 < placed.length) tcPr += '<w:vMerge w:val="restart"/>'
          const fill = officeHex(cell.fill)
          if (fill) tcPr += `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`
          const inner = this.blocks(cell.paras, Math.max(16, w / TW_PX - 14))
          // a cell ends with a paragraph
          if (!inner.endsWith('</w:p>')) this.onPara?.(null)
          x += `<w:tc><w:tcPr>${tcPr}</w:tcPr>${inner.endsWith('</w:p>') ? inner : inner + '<w:p/>'}</w:tc>`
        }
        end = col + span
      }
      // a short row: empty cells to the grid's end
      for (let col = end; col < cols; col++) this.onPara?.(null)
      for (let col = end; col < cols; col++) x += `<w:tc><w:tcPr><w:tcW w:w="${grid[col]}" w:type="dxa"/></w:tcPr><w:p/></w:tc>`
      x += '</w:tr>'
    })
    return x + '</w:tbl>'
  }
}

/**
 * The paragraphs of the document `parasToDocx` builds, in order (the order their ids count in): which of `paras` each
 * is of, null for one of no paragraph of the source.
 */
export function paragraphOrder(paras: ImportPara[]): (ImportPara | null)[] {
  const out: (ImportPara | null)[] = []
  const writer = new BodyWriter(624, 840, false)
  writer.onPara = (p) => out.push(p)
  writer.blocks(paras)
  return out
}

/**
 * The body XML of paragraphs put into another document (the RTF body of a mail message): formatting, tables and
 * rules; no links, pictures or lists, which need parts of the document they are in.
 */
export function parasXml(paras: ImportPara[], opts: DocxOptions = {}): string {
  return new BodyWriter(opts.landscape ? 864 : 624, opts.landscape ? 600 : 840, false).blocks(paras)
}

/** Builds a document (Letter, 1" margins, Calibri 11) from paragraphs of formatted runs, tables and pictures. */
export function parasToDocx(paras: ImportPara[], opts: DocxOptions = {}): Promise<Blob> {
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
  // the text area in px: 6.5" × 9" (portrait), 9" × 6.5" (landscape)
  const area = opts.area ?? (opts.landscape ? { w: 864, h: 600 } : { w: 624, h: 840 })
  const out = new BodyWriter(area.w, area.h)
  const body = out.blocks(paras) || '<w:p/>'
  const { links, media, nums, codeIds } = out
  // equations (TeX math): Office Math, with the TeX in attributes Word is told it may ignore
  // (wherever one is: a table cell too)
  const math = out.math || /<oe:md(Mark|Pic) /.test(body) ? ` xmlns:m="${M_NS}" xmlns:mc="${MC_NS}" xmlns:oe="${OE_NS}" mc:Ignorable="oe"` : ''
  const { fresh } = opts
  const sect = `<w:sectPr>${fresh ? `<w:pgSz w:w="${fresh.page[0]}" w:h="${fresh.page[1]}"/>` : opts.landscape ? '<w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/>' : '<w:pgSz w:w="12240" w:h="15840"/>'}<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>`
  const styles =
    `${XML}<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Calibri" w:cs="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:lang ${fresh?.lang ?? 'w:val="en-US"'}/></w:rPr></w:rPrDefault>` +
    '<w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>' +
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>' +
    headingStyles() +
    '<w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/><w:uiPriority w:val="34"/><w:qFormat/><w:pPr><w:spacing w:after="40"/><w:ind w:left="720"/><w:contextualSpacing/></w:pPr></w:style>' +
    '<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/><w:uiPriority w:val="1"/><w:semiHidden/></w:style>' +
    codeStylesXml(codeIds) +
    '</w:styles>'
  const rels =
    `${XML}<Relationships xmlns="${PKG_REL}"><Relationship Id="rId1" Type="${REL}/styles" Target="styles.xml"/><Relationship Id="rId2" Type="${REL}/numbering" Target="numbering.xml"/>` +
    (fresh ? `<Relationship Id="rId3" Type="${REL}/settings" Target="settings.xml"/>` : '') +
    links.map((u, k) => `<Relationship Id="rIdL${k + 1}" Type="${REL}/hyperlink" Target="${escAttr(u)}" TargetMode="External"/>`).join('') +
    media.map((m, k) => `<Relationship Id="rIdM${k + 1}" Type="${REL}/image" Target="media/${m.name}"/>`).join('') +
    '</Relationships>'
  const pack = new OoxmlPack('word/document.xml', DOCX_MIME)
  pack.add('word/document.xml', `${XML}<w:document xmlns:w="${W}" xmlns:r="${REL}"${math}><w:body>${body}${sect}</w:body></w:document>`)
  pack.add('word/_rels/document.xml.rels', rels)
  pack.add('word/styles.xml', styles, `${WML_CT}.styles+xml`)
  pack.add('word/numbering.xml', numberingXml(nums), `${WML_CT}.numbering+xml`)
  if (fresh) {
    // (what Word 2013 and later write in theirs: without it a document opens in compatibility mode)
    const compat = [['compatibilityMode', 15], ['overrideTableStyleFontSizeAndJustification', 1], ['enableOpenTypeFeatures', 1], ['doNotFlipMirrorIndents', 1], ['differentiateMultirowTableHeaders', 1]]
    pack.add(
      'word/settings.xml',
      `${XML}<w:settings xmlns:w="${W}"><w:characterSpacingControl w:val="doNotCompress"/><w:compat>${compat.map(([k, v]) => `<w:compatSetting w:name="${k}" w:uri="http://schemas.microsoft.com/office/word" w:val="${v}"/>`).join('')}</w:compat></w:settings>`,
      `${WML_CT}.settings+xml`,
    )
    addDocProps(pack, fresh.props)
  }
  for (const m of media) pack.addMedia(`word/media/${m.name}`, m.data)
  return pack.pack()
}
