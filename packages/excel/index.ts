import { sheetsToXlsx } from './src/create'
import { openPackage, type Input } from 'bm-office-core/archive/open'
import { fileDefaults, type NewFileOptions } from 'bm-office-core/ooxml/blank'
import { XlsxWorkbook } from './src/workbook'
export { XlsxWorkbook, type Input, type NewFileOptions }
export type * from './src/types'
export { FontBook, canvasMeasurer } from 'bm-office-core/font/index'
export { pageToSvg } from 'bm-office-core/draw/svg'
export { colName, colIndex } from './src/workbook'
export { XlsxEditor } from './src/edit/editor'
export { workbookPages } from './src/drawing/draw'
export { rowsToXlsx, sheetsToXlsx } from './src/create'
export { formatValue, formatGeneral, serialToDate } from 'bm-office-core/charts/numfmt'

export async function open(input: Input) {
  const { pkg, path } = await openPackage(input, 'xlsx')
  return XlsxWorkbook.open(pkg, path)
}

export function newFile(options?: NewFileOptions) {
  return sheetsToXlsx([{ name: 'Sheet1', rows: [] }], false, fileDefaults(options).props)
}

export async function create(options?: NewFileOptions) {
  return open(await newFile(options))
}
