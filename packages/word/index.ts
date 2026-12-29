import { parasToDocx } from './src/create'
import { openPackage, type Input } from 'bm-office-core/archive/open'
import { wordDefaults } from './src/blank'
import type { NewFileOptions } from 'bm-office-core/ooxml/blank'
import { DocxDocument } from './src/parser'
export { DocxDocument, type Input, type NewFileOptions }
export type * from './src/types'
export { FontBook, canvasMeasurer } from 'bm-office-core/font/index'
export { pageToSvg } from 'bm-office-core/draw/svg'
export { saveDocx } from './src/writer'
export { docxPages, readDocx } from './src/layout/index'
export { textToParas, parasToDocx } from './src/create'

export async function open(input: Input) {
  const { pkg, path } = await openPackage(input, 'docx')
  return DocxDocument.open(pkg, path)
}

export function newFile(options?: NewFileOptions) {
  return parasToDocx([], { fresh: wordDefaults(options) })
}

export async function create(options?: NewFileOptions) {
  return open(await newFile(options))
}
