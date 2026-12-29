export * from '../../../core/src/ooxml/package'
export * from '../../../powerpoint/src/presentation-xml'
import { XML_HEAD, Part, OoxmlPack } from '../../../core/src/ooxml/package'
import { escAttr, escText } from '../../../core/src/xml/raw'
import type { PartData } from '../../../core/src/archive/zipwrite'
export const WML_CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml'
export const SML_CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml'
export const WML_NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" ' +
  'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"'

export const SML_NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
export const SML_NS_R = `${SML_NS} xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`

// ---------------------------------------------------------------- WordprocessingML helpers

const WML_SEP_PPR = '<w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'

/** Word's required separator (-1) and continuationSeparator (0) entries for footnotes / endnotes */
function wmlNoteSeparators(kind: 'footnote' | 'endnote'): string {
  return (
    `<w:${kind} w:type="separator" w:id="-1"><w:p>${WML_SEP_PPR}<w:r><w:separator/></w:r></w:p></w:${kind}>` +
    `<w:${kind} w:type="continuationSeparator" w:id="0"><w:p>${WML_SEP_PPR}<w:r><w:continuationSeparator/></w:r></w:p></w:${kind}>`
  )
}

/** footnotes.xml / endnotes.xml: Word's separators, then the notes */
export function wmlNotesXml(kind: 'footnote' | 'endnote', notes: string, ns = WML_NS): string {
  return `${XML_HEAD}<w:${kind}s ${ns}>${wmlNoteSeparators(kind)}${notes}</w:${kind}s>`
}

/** wraps body XML in `<w:document><w:body>…</w:body></w:document>` */
export function wmlDocumentXml(body: string, finalSect = '', ns = WML_NS): string {
  return `${XML_HEAD}<w:document ${ns}><w:body>${body || '<w:p/>'}${finalSect}</w:body></w:document>`
}

// ---------------------------------------------------------------- SpreadsheetML helpers

/**
 * Excel sheet name: forbidden characters replaced, 31-char limit, case-insensitive deduplication. `biff`: a name Excel
 * wrote itself, whose spaces at the ends are kept (a control character, from a damaged file, is replaced).
 */
export function smlSheetName(name: string, used: Set<string>, biff = false): string {
  const re = biff ? /[[\]:*?/\\\u0000-\u001f]/g : /[[\]:*?/\\]/g
  const cut = name.replace(re, '_').replace(/^'+|'+$/g, '').slice(0, 31)
  const base = (biff ? cut : cut.trim()) || 'Sheet'
  let out = base
  for (let k = 2; used.has(out.toLowerCase()); k++) out = `${base.slice(0, 31 - ` (${k})`.length)} (${k})`
  used.add(out.toLowerCase())
  return out
}

/** Deduplicating builder for XLSX `xl/styles.xml` (fonts, fills, borders, numFmts, cellXfs). */
export class StyleSheetBuilder {
  private fontIds = new Map<string, number>()
  private fillIds = new Map<string, number>()
  private borderIds = new Map<string, number>()
  private fmtIds = new Map<string, number>()
  private xfIds = new Map<string, number>()
  readonly fontXml: string[] = []
  readonly fillXml = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>']
  readonly borderXml = ['<border><left/><right/><top/><bottom/><diagonal/></border>']
  private fmtList: string[] = []
  readonly xfXml: string[] = []

  private intern(map: Map<string, number>, list: string[], xml: string, offset = 0): number {
    let id = map.get(xml)
    if (id === undefined) {
      id = list.length + offset
      map.set(xml, id)
      list.push(xml)
    }
    return id
  }

  addFont(xml: string): number {
    return this.intern(this.fontIds, this.fontXml, xml)
  }

  addFill(xml: string): number {
    return this.intern(this.fillIds, this.fillXml, xml)
  }

  addSolidFill(rgb: string | undefined): number {
    if (!rgb) return 0
    return this.addFill(`<fill><patternFill patternType="solid"><fgColor rgb="FF${rgb}"/><bgColor indexed="64"/></patternFill></fill>`)
  }

  addBorder(xml: string): number {
    if (xml === this.borderXml[0]) return 0
    return this.intern(this.borderIds, this.borderXml, xml)
  }

  addNumFmt(code: string | undefined): number {
    if (!code) return 0
    return this.intern(this.fmtIds, this.fmtList, code, 164)
  }

  addXf(xml: string): number {
    return this.intern(this.xfIds, this.xfXml, xml)
  }

  /** Serializes `xl/styles.xml`. Pass `explicitFormats` when custom format IDs come from an external table (e.g. BIFF). */
  xml(explicitFormats?: Iterable<[number, string]>, ns = SML_NS): string {
    const fmts = explicitFormats
      ? [...explicitFormats].map(([id, code]) => `<numFmt numFmtId="${id}" formatCode="${escAttr(code)}"/>`)
      : [...this.fmtIds].map(([code, id]) => `<numFmt numFmtId="${id}" formatCode="${escAttr(code)}"/>`)
    return (
      `${XML_HEAD}<styleSheet ${ns}>` +
      (fmts.length ? `<numFmts count="${fmts.length}">${fmts.join('')}</numFmts>` : '') +
      `<fonts count="${this.fontXml.length}">${this.fontXml.join('')}</fonts>` +
      `<fills count="${this.fillXml.length}">${this.fillXml.join('')}</fills>` +
      `<borders count="${this.borderXml.length}">${this.borderXml.join('')}</borders>` +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      `<cellXfs count="${this.xfXml.length}">${this.xfXml.join('')}</cellXfs>` +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'
    )
  }
}

/** xl/sharedStrings.xml from a list of plain strings */
export function smlSharedStringsXml(strings: Iterable<string>, count: number, ns = SML_NS): string {
  const sst = [...strings].map((t) => `<si><t xml:space="preserve">${escText(t)}</t></si>`).join('')
  return `${XML_HEAD}<sst ${ns} count="${count}" uniqueCount="${count}">${sst}</sst>`
}

export interface XlsxPackSheet {
  name: string
  data: PartData
  part?: Part
  state?: 'hidden' | 'veryHidden'
}

/** a package for a workbook of `sheets` sheets: its own parts come before the extra ones (comments) in `[Content_Types].xml` */
export function xlsxPack(sheets: number): OoxmlPack {
  const pack = new OoxmlPack('xl/workbook.xml', `${SML_CT}.sheet`)
  pack.declare('xl/styles.xml', `${SML_CT}.styles+xml`)
  pack.declare('xl/sharedStrings.xml', `${SML_CT}.sharedStrings+xml`)
  for (let k = 1; k <= sheets; k++) pack.declare(`xl/worksheets/sheet${k}.xml`, `${SML_CT}.worksheet+xml`)
  return pack
}

/** how a workbook made from another format says so (`fileVersion appName`) */
export const CONVERTED = 'converted'

/** Writes an XLSX package (workbook, sheets, styles, sharedStrings, and any extra parts already added to `pack`, an `xlsxPack`). */
export function packXlsx(opts: {
  pack?: OoxmlPack
  sheets: XlsxPackSheet[]
  stylesXml: string
  sharedStringsXml: string
  activeTab: number
  firstSheet?: number
  date1904?: boolean
  workbookPr?: boolean
  definedNames?: string
  fullCalcOnLoad?: boolean
  /** made from a file of another format, not every macro and name of which is kept */
  converted?: boolean
}): Promise<Blob> {
  const pack = opts.pack ?? xlsxPack(opts.sheets.length)
  const wb = new Part('xl/workbook.xml')
  const sheetTags = opts.sheets
    .map((s, k) => {
      const path = `xl/worksheets/sheet${k + 1}.xml`
      pack.add(path, s.data, undefined, s.part)
      const rid = wb.rel('worksheet', `worksheets/sheet${k + 1}.xml`)
      return `<sheet name="${escAttr(s.name)}" sheetId="${k + 1}"${s.state ? ` state="${s.state}"` : ''} r:id="${rid}"/>`
    })
    .join('')
  wb.rel('styles', 'styles.xml')
  wb.rel('sharedStrings', 'sharedStrings.xml')
  pack.add('xl/styles.xml', opts.stylesXml)
  pack.add('xl/sharedStrings.xml', opts.sharedStringsXml)
  const pr = opts.date1904 ? '<workbookPr date1904="1"/>' : opts.workbookPr ? '<workbookPr/>' : ''
  const first = opts.firstSheet && opts.firstSheet > 0 ? ` firstSheet="${opts.firstSheet}"` : ''
  const wbXml =
    `${XML_HEAD}<workbook ${SML_NS_R}>${opts.converted ? `<fileVersion appName="${CONVERTED}"/>` : ''}${pr}<bookViews><workbookView${first} activeTab="${Math.max(0, opts.activeTab)}"/></bookViews>` +
    `<sheets>${sheetTags}</sheets>${opts.definedNames ?? ''}${opts.fullCalcOnLoad ? '<calcPr fullCalcOnLoad="1"/>' : ''}</workbook>`
  return pack.addMain(wb, wbXml).pack()
}

/** xl/drawings/vmlDrawingN.vml: the note boxes (Excel shows a comment from its shape); shape ids from `block` on */
export function smlVmlNotes(notes: { r: number; c: number; shown?: boolean }[], block: number): string {
  const blocks = Array.from({ length: Math.ceil((notes.length + 1) / 1024) }, (_, i) => block + i).join(',')
  const shapes = notes
    .map(
      ({ r, c, shown }, i) =>
        `<v:shape id="_x0000_s${block * 1024 + i + 1}" type="#_x0000_t202" style="position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:108pt;height:59.25pt;z-index:${i + 1};visibility:${shown ? 'visible' : 'hidden'}" fillcolor="#ffffe1" o:insetmode="auto">` +
        '<v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/>' +
        '<v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox>' +
        `<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${c + 1}, 15, ${r}, 2, ${c + 3}, 15, ${r + 4}, 16</x:Anchor><x:AutoFill>False</x:AutoFill>` +
        `<x:Row>${r}</x:Row><x:Column>${c}</x:Column>${shown ? '<x:Visible/>' : ''}</x:ClientData></v:shape>`,
    )
    .join('')
  return (
    '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">' +
    `<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${blocks}"/></o:shapelayout>` +
    '<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>' +
    `${shapes}</xml>`
  )
}

