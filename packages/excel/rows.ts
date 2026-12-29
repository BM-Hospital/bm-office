import { defineExtension } from 'bm-office-core/extensions'
import { relOfType } from 'bm-office-core/archive/opc'
import { kid, kids, parseXmlStream } from 'bm-office-core/xml/parser'
import { colIndex } from './src/column'
import { decodeX } from './src/decode'
import { MAX_ROWS, MAX_COL } from './src/limits'
import { joined, ZIP_LIMITS } from 'bm-office-core/utils/limits'

export interface Row {
  index: number
  cells: { column: number; value: string | number | boolean | null }[]
}

function append(a: string, b: string) {
  return joined(a, b, 'A text of the sheet', ZIP_LIMITS.run)
}

async function readStrings(stream: ReadableStream<Uint8Array>) {
  const strings: string[] = []
  let value = '',
    capture = false
  await parseXmlStream(stream, {
    open(name) {
      if (name === 'rPh' || name === 'extLst') return true
      if (name === 'si') value = ''
      if (name === 't') capture = true
    },
    text(t) {
      if (capture) value = append(value, t)
    },
    close(name) {
      if (name === 't') capture = false
      if (name === 'si') strings.push(decodeX(value))
    },
  })
  return strings
}

function cellValue(type: string, raw: string, strings: string[]) {
  if (type === 'str' || type === 'inlineStr') return decodeX(raw)
  if (!raw) return null
  if (type === 's') return strings[Number(raw)] ?? null
  if (type === 'b') return raw === '1' || raw === 'true'
  if (type === 'e' || type === 'd') return raw
  const n = Number(raw)
  return Number.isFinite(n) ? n : raw
}

// Decode only cached values. Sparse coordinates never allocate intermediate empty cells.
async function readRows(stream: ReadableStream<Uint8Array>, strings: string[]) {
  const rows: Row[] = []
  let inData = false,
    capture = false,
    index = -1,
    column = -1,
    type = '',
    raw = ''
  let row: Row | undefined
  await parseXmlStream(stream, {
    open(name, a) {
      if (name === 'sheetData') inData = true
      if (!inData) return name !== 'worksheet'
      if (name === 'rPh' || name === 'extLst' || name === 'f' || name === 'rPr') return true
      if (name === 'row') {
        index = a.r === undefined ? index + 1 : Number(a.r) - 1
        if (!Number.isInteger(index) || index < 0 || index >= MAX_ROWS) return true
        row = { index, cells: [] }
        column = -1
      } else if (row && name === 'c') {
        column = a.r ? colIndex(a.r) : column + 1
        if (column < 0 || column >= MAX_COL) return true
        type = a.t ?? 'n'
        raw = ''
      } else if (name === 'v' || (type === 'inlineStr' && name === 't')) capture = true
    },
    text(t) {
      if (capture) raw = append(raw, t)
    },
    close(name) {
      if (name === 'v' || name === 't') capture = false
      else if (name === 'c' && row) row.cells.push({ column, value: cellValue(type, raw, strings) })
      else if (name === 'row' && row) {
        if (row.cells.length) rows.push(row)
        row = undefined
      } else if (name === 'sheetData') inData = false
    },
  })
  return rows
}

export const ExcelRows = defineExtension({
  format: 'xlsx',
  name: 'rows',
  setup: ({ pkg, path }) => {
    async function metadata() {
      const root = await pkg.xml(path)
      const rels = await pkg.rels(path)
      const sheets = kids(kid(root, 'sheets'), 'sheet')
        .map((s) => rels.get(s.a['r:id']))
        .filter((r) => r?.type.endsWith('/worksheet'))
      const rel = relOfType(rels, 'sharedStrings')
      return { sheets, rel }
    }
    let info: ReturnType<typeof metadata> | undefined
    let strings: Promise<string[]> | undefined
    return async (index = 0) => {
      const { sheets, rel } = await (info ??= metadata())
      const sheet = sheets[index]
      if (!Number.isInteger(index) || !sheet) throw new RangeError('Invalid worksheet index')
      if (sheet.external || !pkg.has(sheet.target)) throw new Error('Missing worksheet')
      const sst = await (strings ??=
        rel && !rel.external ? pkg.stream(rel.target).then(readStrings) : Promise.resolve([]))
      return readRows(await pkg.stream(sheet.target), sst)
    }
  },
})
