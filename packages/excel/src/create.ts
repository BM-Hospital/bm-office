import { addDocProps, type DocProps } from 'bm-office-core/ooxml/properties'
import { sheetName } from './names'
import { OoxmlPack, Part, XML_HEAD as XML } from 'bm-office-core/ooxml/package'
import { escAttr, escText } from 'bm-office-core/xml/raw'

/** whether a field of delimited text has to be in quotes: it holds the separator, a quote, a line break or outer spaces */
export const needsQuotes = (v: string, sep: string): boolean => v.includes(sep) || /["\r\n]/.test(v) || /^\s|\s$/.test(v)

export const inQuotes = (v: string): string => `"${v.replace(/"/g, '""')}"`

/** rows as delimited text: a field is quoted when it has to be */
export function toCsv(rows: string[][], sep = ','): string {
  const q = (v: string) => (needsQuotes(v, sep) ? inQuotes(v) : v)
  return rows.map((r) => r.map(q).join(sep)).join('\r\n') + '\r\n'
}

const SML_CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml'
const SML_NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
const SML_NS_R = `${SML_NS} xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`
const XLSX_MIME = `${SML_CT}.sheet`

// ---------------------------------------------------------------- CSV → XLSX

/** Separator of a delimited text file: tab, semicolon (European CSV) or comma. */
export function detectSeparator(text: string): string {
  // (what is between quotes is a field's text: "Doe, Jane";"x, y";z has two semicolons, not four commas)
  const line = text.slice(0, 4096).split(/\r?\n/, 1)[0].replace(/"(?:[^"]|"")*"/g, '')
  const count = (ch: string) => line.split(ch).length - 1
  const tabs = count('\t')
  const semis = count(';')
  const commas = count(',')
  if (tabs > 0 && tabs >= semis && tabs >= commas) return '\t'
  return semis > commas ? ';' : ','
}

/** RFC 4180 parser (quoted fields, escaped quotes, CRLF / LF, newlines inside quotes). */
export function parseCsv(text: string, sep = detectSeparator(text)): string[][] {
  const rows: string[][] = []
  let row: string[] = []
  let field = ''
  let quoted = false
  let i = text.charCodeAt(0) === 0xfeff ? 1 : 0
  const n = text.length
  for (; i < n; i++) {
    const ch = text[i]
    if (quoted) {
      if (ch === '"') {
        if (text[i + 1] === '"') {
          field += '"'
          i++
        } else quoted = false
      } else field += ch
    } else if (ch === '"' && field === '') quoted = true
    else if (ch === sep) {
      row.push(field)
      field = ''
    } else if (ch === '\n' || ch === '\r') {
      if (ch === '\r' && text[i + 1] === '\n') i++
      row.push(field)
      rows.push(row)
      row = []
      field = ''
    } else field += ch
  }
  if (field !== '' || row.length) {
    row.push(field)
    rows.push(row)
  }
  return rows
}

function colName(c: number): string {
  let s = ''
  for (let n = c + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s
  return s
}

// (the point before the digits after it: `\d+\.?\d*` splits a run of digits every way, quadratic on a long one)
const NUMBER = /^[-+]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][-+]?\d+)?$/

/** the digits of a number as written: those of its mantissa, without the zeros at either end */
function significant(t: string): string {
  const d = t.replace(/[eE].*$/, '').replace(/\D/g, '')
  let a = 0
  let b = d.length
  while (a < b && d[a] === '0') a++
  while (b > a && d[b - 1] === '0') b--
  return d.slice(a, b)
}

/**
 * Whether number `x` keeps what the field `t` (of more than 15 digits) says. A whole number written out is a code (a
 * card number, an id). With a point or an exponent: up to 15 significant digits, or the digits the double itself is
 * written with (the 16 or 17 that programs write for one).
 */
function held(t: string, x: number): boolean {
  // (also written with `.00`: a card number a program took for an amount)
  if (!/[.eE]/.test(t) || /^[-+]?\d{16,}\.0*$/.test(t)) return false
  // (written as the double writes itself, as programs do: most of such a column)
  if (String(x) === t) return true
  const own = significant(t)
  return own.length <= 15 || (own.length <= 17 && (own === significant(String(x)) || own === significant(x.toPrecision(own.length))))
}

/**
 * What a delimited text field holds: a number (not a code like "007", nor one with more digits than a number keeps),
 * a boolean, or text (null). `decimalComma`: "12,5" is a number. Cheap for the common case: text allocates nothing.
 */
export function fieldValue(v: string, decimalComma = false): number | boolean | null {
  let t = v
  if (t.charCodeAt(0) <= 32 || t.charCodeAt(t.length - 1) <= 32) t = t.trim()
  const n = t.length
  if (!n) return null
  const c0 = t.charCodeAt(0)
  // a digit, a sign or a decimal point first: a number, or text that looks like one
  if ((c0 >= 48 && c0 <= 57) || c0 === 45 || c0 === 43 || c0 === 46 || (decimalComma && c0 === 44)) {
    if (decimalComma && /^[-+]?\d*,\d+(?:[eE][-+]?\d+)?$/.test(t)) t = t.replace(',', '.')
    if (!NUMBER.test(t) || /^[-+]?0\d/.test(t)) return null
    let digits = 0
    for (let i = 0; i < t.length; i++) {
      const c = t.charCodeAt(i)
      if (c >= 48 && c <= 57) digits++
    }
    // (1e999 is a number of no cell: "Infinity" written into the workbook, which Excel calls damaged)
    const x = Number(t)
    return Number.isFinite(x) && (digits <= 15 || held(t, x)) ? x : null
  }
  if ((n === 4 || n === 5) && (c0 === 116 || c0 === 84 || c0 === 102 || c0 === 70)) {
    const l = t.toLowerCase()
    if (l === 'true') return true
    if (l === 'false') return false
  }
  return null
}

const zeros = (n: number) => (n ? '.' + '0'.repeat(n) : '')

/**
 * The number formats a field of a text file can be given, so that its number is written as the file has it. A fixed
 * list: a sheet read as it streams has no formats made for it one by one.
 */
export const FIELD_FORMATS: readonly string[] = [
  // (trailing zeros: `1.10`, `100.00`)
  ...Array.from({ length: 15 }, (_, i) => '0' + zeros(i + 1)),
  ...Array.from({ length: 7 }, (_, i) => '#,##0' + zeros(i)),
  ...Array.from({ length: 5 }, (_, i) => '0' + zeros(i) + '%'),
  ...['$', '€', '£', '¥'].flatMap((s) => ['0', '0.00', '#,##0', '#,##0.00'].map((f) => `"${s}"${f}`)),
  ...['€', '₫'].flatMap((s) => ['0', '0.00', '#,##0', '#,##0.00'].map((f) => `${f} "${s}"`)),
  // (`+1.5`: a number with the sign it was written with)
  ...Array.from({ length: 7 }, (_, i) => `+0${zeros(i)};-0${zeros(i)}`),
]
const FIELD_FORMAT = new Map(FIELD_FORMATS.map((f, i) => [f, i + 1]))

/** how the numbers of a text file are written: the one decimal mark it has where its separator is `;` */
export interface FieldSigns {
  /** a comma is read as a decimal mark, and so is a point where it groups nothing */
  decimalComma: boolean
  /** the file's decimal mark is the comma, and a point between groups of three digits is its thousands separator; else a comma is */
  pointGroups: boolean
}

/**
 * The signs of a text file, for reading it and for writing it again (`FormReader`). `cut`: `sample` is the start of a
 * longer text, and may end inside a field.
 */
export const fieldSigns = (sep: string, sample: string, cut = false): FieldSigns => {
  // (a `;` file is one of a comma-decimal country, unless most of its numbers say the point is the decimal mark)
  const comma = sep === ';'
  return { decimalComma: comma, pointGroups: comma && !writesPoint(sample, cut) }
}

/** how much of a file says which decimal mark it has: the same part for everyone who reads it */
export const SIGNS_SAMPLE = 1 << 16

/** a number with a decimal comma */
const DECIMAL_COMMA = /^-?(?:\d+,(?:\d{1,2}|\d{4,})|0,\d+|[1-9]\d{0,2}(?:\.\d{3})+,\d+)$/
/** points that group thousands: they say the comma is the decimal mark too */
const GROUPED_BY_POINTS = /^-?[1-9]\d{0,2}(?:\.\d{3})+$/
/** an address of four numbers, also padded (`192.168.001.010`), which is no number grouped by points (`1.200.000.000` is one: no address is written with `000`) */
const ADDRESS = /^(?:(?:25[0-5]|2[0-4]\d|1\d\d|0?[1-9]\d|(?:00)?[1-9]|0)(?:\.(?!$)|$)){4}$/
/** and one that says it is the point (`2,000` says nothing: among decimal commas it is two) */
const SAYS_POINT = /^-?(?:\d+\.(?:\d{1,2}|\d{4,})|0\.\d+|[1-9]\d{0,2}(?:,\d{3})+\.\d+|[1-9]\d{0,2}(?:,\d{3}){2,})$/

function writesPoint(sample: string, cut: boolean): boolean {
  const fields = sample.slice(0, SIGNS_SAMPLE).split(/[;\r\n]/)
  // (`25.000` cut after `25.00` would say the opposite)
  if (cut || sample.length > SIGNS_SAMPLE) fields.pop()
  let points = 0
  // (`0.125` can be nothing grouped: with it, and no decimal comma, the point is the mark, however many `3.140` follow)
  let below = false
  let comma = false
  for (const raw of fields) {
    // (by steps: a pattern for spaces at the end is tried from every one of them, over a run of them quadratic)
    let f = raw.trim()
    if (f[0] === '"') f = f.slice(1)
    if (f.endsWith('"')) f = f.slice(0, -1)
    if (f.endsWith('%')) f = f.slice(0, -1)
    if (DECIMAL_COMMA.test(f)) {
      comma = true
      points--
    } else if (GROUPED_BY_POINTS.test(f)) {
      if (!ADDRESS.test(f)) points--
    } else if (SAYS_POINT.test(f)) {
      below ||= /^-?0\./.test(f)
      points++
    }
  }
  return points > 0 || (below && !comma)
}

/** the currency signs a number may begin with, and those it may end with after a space */
const BEFORE = ['$', '€', '£', '¥']
const AFTER = ['€', '₫']
/**
 * The formats of `FIELD_FORMATS` (from 1) by what a field shows: its sign (none, `%`, one before, one after), whether
 * it is grouped, its decimals. Looked up so, a large file builds no format code for each of its numbers.
 */
const SHAPES: number[][][] = ['', '%', ...BEFORE.map((s) => `"${s}"`), ...AFTER.map((s) => ` "${s}"`)].map((sign, i) =>
  ['0', '#,##0'].map((base) =>
    Array.from({ length: 16 }, (_, d) => {
      const n = base + zeros(d)
      return FIELD_FORMAT.get(i === 1 ? n + '%' : i < 2 + BEFORE.length ? sign + n : n + sign) ?? 0
    }),
  ),
)

const digit = (t: string, i: number) => {
  const d = t.charCodeAt(i) - 48
  return d >= 0 && d <= 9 ? d : -1
}

/**
 * A field of a text file as its cell holds it: its value (null: text) and the format of `FIELD_FORMATS` (from 1; 0:
 * none) that writes that value as the field is. A number no format writes so stays text where its spelling is part of
 * what it says (`+84…`, `1E5`). Amounts, percentages and grouped numbers are numbers with their format.
 */
export function fieldForm(v: string, signs: FieldSigns): { k: number | boolean | null; fmt: number } {
  let k = fieldValue(v, signs.decimalComma)
  const c0 = v.charCodeAt(0)
  // (most of a large file: a number that ends in no zero, or has no mark at all, is written as it is, unless a mark
  // before its last three digits groups them)
  if (typeof k === 'number' && c0 !== 43 && (v.charCodeAt(v.length - 1) > 48 || (Number.isInteger(k) && !v.includes('.') && !v.includes(','))) && !(signs.decimalComma && v.charCodeAt(v.length - 4) === (signs.pointGroups ? 46 : 44)) && !/[eE]/.test(v)) return { k, fmt: 0 }
  if (typeof k === 'boolean' || (k === null && !/^\s*[-$€£¥\d]/.test(v))) return { k, fmt: 0 }
  const t = v.trim()
  // (a `+` before seven digits or more is a telephone number)
  if (typeof k === 'number' && ((t[0] === '+' && t.replace(/\D/g, '').length >= 7) || /^-?\d+[eE]\d+$/.test(t))) return { k: null, fmt: 0 }
  if (typeof k === 'number' && t[0] === '+') {
    const m = (signs.decimalComma ? /^(?:0|[1-9]\d*)(?:[.,](\d+))?$/ : /^(?:0|[1-9]\d*)(?:\.(\d+))?$/).exec(t.slice(1))
    return { k, fmt: (m && FIELD_FORMAT.get(`+0${zeros(m[1]?.length ?? 0)};-0${zeros(m[1]?.length ?? 0)}`)) || 0 }
  }
  // one pass over the field, with no string of its own made (a file may hold millions of these)
  let i = 0
  let end = t.length
  let minus = t[0] === '-'
  if (minus) i++
  let shape = BEFORE.indexOf(t[i]) + 2
  if (shape > 1) {
    i++
    if (!minus && t[i] === '-') {
      minus = true
      i++
    }
  } else {
    shape = 0
    if (t[end - 1] === '%') {
      shape = 1
      end--
    } else if (t[end - 2] === ' ' && AFTER.includes(t[end - 1])) {
      shape = 2 + BEFORE.length + AFTER.indexOf(t[end - 1])
      end -= 2
    }
  }
  const group = signs.pointGroups ? '.' : ','
  const first = i
  let x = 0
  /** digits from the first that is not 0 */
  let significant = 0
  const take = (d: number) => {
    x = x * 10 + d
    if (significant || d) significant++
  }
  for (let d; (d = digit(t, i)) >= 0; i++) take(d)
  const whole = i - first
  if (!whole) return { k, fmt: 0 }
  let grouped = false
  if (whole <= 3 && t[first] !== '0')
    while (t[i] === group && digit(t, i + 1) >= 0 && digit(t, i + 2) >= 0 && digit(t, i + 3) >= 0 && digit(t, i + 4) < 0) {
      for (let j = 1; j <= 3; j++) take(digit(t, i + j))
      i += 4
      grouped = true
    }
  // (`007` is a code)
  if (!grouped && whole > 1 && t[first] === '0') return { k, fmt: 0 }
  let decimals = 0
  let zero = false
  if (grouped ? t[i] === (signs.pointGroups ? ',' : '.') : t[i] === '.' || (signs.decimalComma && t[i] === ',')) {
    i++
    for (let d; (d = digit(t, i)) >= 0; i++, decimals++) {
      take(d)
      zero = d === 0
    }
    if (!decimals) return { k, fmt: 0 }
  }
  // (`100.00`, `12,50`: the zeros are written by the format; `.5` and the like are left as they were read. More digits
  // than a number keeps: as it was read.)
  if (grouped && signs.pointGroups && ADDRESS.test(t)) return { k, fmt: 0 }
  if (i !== end || (!grouped && !shape && !zero) || significant > 15 || decimals > 15 || (!x && minus)) return { k, fmt: 0 }
  const fmt = SHAPES[shape][grouped ? 1 : 0][decimals]
  if (!fmt) return { k, fmt: 0 }
  // (a whole number of up to 15 digits over a power of ten: rounded once, as reading the text rounds)
  const value = x / 10 ** (decimals + (shape === 1 ? 2 : 0))
  return { k: minus ? -value : value, fmt }
}

/** Value written for a CSV field: numbers (but not codes like "007") and booleans keep their type. */
function cellXml(ref: string, v: string, decimalComma: boolean, signs?: FieldSigns, styles?: Map<number, number>): string {
  if (v === '') return ''
  const form = signs ? fieldForm(v, signs) : undefined
  const k = form ? form.k : fieldValue(v, decimalComma)
  let style = 0
  if (form?.fmt) {
    style = styles!.get(form.fmt) ?? 0
    if (!style) styles!.set(form.fmt, (style = styles!.size + 1))
  }
  if (typeof k === 'number') return `<c r="${ref}"${style ? ` s="${style}"` : ''}><v>${k}</v></c>`
  if (typeof k === 'boolean') return `<c r="${ref}" t="b"><v>${k ? 1 : 0}</v></c>`
  return `<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${escText(v)}</t></is></c>`
}

export interface ImportSheet {
  name?: string
  rows: string[][]
  merges?: { r0: number; c0: number; r1: number; c1: number }[]
}

function uniqueSheetName(raw: string, used: Set<string>, fallback: string): string {
  const base = sheetName(raw) || fallback
  let name = base
  for (let k = 2; used.has(name.toLowerCase()); k++) {
    const suffix = ` (${k})`
    name = base.slice(0, Math.max(1, 31 - suffix.length)).trimEnd() + suffix
  }
  used.add(name.toLowerCase())
  return name
}

/**
 * Builds a workbook of one or more sheets from rows of text and optional merged ranges.
 * `decimalComma`: "12,5" is a number (semicolon-separated files from comma-decimal locales).
 */
export function sheetsToXlsx(sheets: ImportSheet[], decimalComma = false, props?: DocProps, signs?: FieldSigns): Promise<Blob> {
  const list = sheets.length ? sheets : [{ name: 'Sheet1', rows: [] }]
  const pack = new OoxmlPack('xl/workbook.xml', XLSX_MIME)
  const wb = new Part('xl/workbook.xml')
  const used = new Set<string>()
  let sheetTags = ''
  // the formats of a text file's fields that cells take, by their place in `FIELD_FORMATS`, in the order they are
  // first taken; all of them where there are no rows: a workbook the rows of the file are then read into
  const taken = new Map<number, number>(signs && !list.some((s) => s.rows.length) ? FIELD_FORMATS.map((_, i) => [i + 1, i + 1]) : [])
  list.forEach((sheet, idx) => {
    const n = idx + 1
    const name = uniqueSheetName(sheet.name ?? '', used, `Sheet${n}`)
    const rid = wb.rel('worksheet', `worksheets/sheet${n}.xml`)
    sheetTags += `<sheet name="${escAttr(name)}" sheetId="${n}" r:id="${rid}"/>`
    const widths: number[] = []
    let data = ''
    sheet.rows.forEach((row, r) => {
      let cells = ''
      row.forEach((v, c) => {
        cells += cellXml(colName(c) + (r + 1), v, decimalComma, signs, taken)
        const len = v.split('\n').reduce((n, l) => Math.max(n, l.length), 0)
        if (len > (widths[c] ?? 0)) widths[c] = len
      })
      if (cells) data += `<row r="${r + 1}">${cells}</row>`
    })
    let cols = ''
    widths.forEach((len, c) => {
      if (len > 9) cols += `<col min="${c + 1}" max="${c + 1}" width="${Math.min(60, len + 2)}" customWidth="1"/>`
    })
    const merges = sheet.merges?.length
      ? `<mergeCells count="${sheet.merges.length}">${sheet.merges.map((m) => `<mergeCell ref="${colName(m.c0)}${m.r0 + 1}:${colName(m.c1)}${m.r1 + 1}"/>`).join('')}</mergeCells>`
      : ''
    pack.add(
      `xl/worksheets/sheet${n}.xml`,
      `${XML}<worksheet ${SML_NS_R}><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/>${cols ? `<cols>${cols}</cols>` : ''}<sheetData>${data}</sheetData>${merges}</worksheet>`,
      `${SML_CT}.worksheet+xml`,
    )
  })
  wb.rel('styles', 'styles.xml')
  const formats = Array.from(taken.keys(), (f) => FIELD_FORMATS[f - 1])
  pack.addMain(wb, `${XML}<workbook ${SML_NS_R}><bookViews><workbookView/></bookViews><sheets>${sheetTags}</sheets></workbook>`)
  pack.add(
    'xl/styles.xml',
    `${XML}<styleSheet ${SML_NS}>` +
      (formats.length ? `<numFmts count="${formats.length}">${formats.map((f, i) => `<numFmt numFmtId="${164 + i}" formatCode="${escAttr(f)}"/>`).join('')}</numFmts>` : '') +
      `<fonts count="1"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts>` +
      '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
      '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      // (of a text file: the formats of `FIELD_FORMATS` after the plain one, in their order)
      `<cellXfs count="${1 + formats.length}"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>` +
      formats.map((_, i) => `<xf numFmtId="${164 + i}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`).join('') +
      '</cellXfs>' +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>',
    `${SML_CT}.styles+xml`,
  )
  addDocProps(pack, props)
  return pack.pack()
}

/**
 * Builds a one-sheet workbook from rows of text.
 * `decimalComma`: "12,5" is a number (semicolon-separated files from comma-decimal locales).
 */
export function rowsToXlsx(rows: string[][], name = 'Sheet1', decimalComma = false): Promise<Blob> {
  let sample = ''
  for (let r = 0; decimalComma && r < rows.length && sample.length < SIGNS_SAMPLE; r++) sample += rows[r].join(';') + '\n'
  const signs = fieldSigns(decimalComma ? ';' : ',', sample)
  return sheetsToXlsx([{ name, rows }], signs.decimalComma, undefined, signs)
}
