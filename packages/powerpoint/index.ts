import { blankPptx } from './src/create'
import { openPackage, type Input } from 'bm-office-core/archive/open'
import { fileDefaults, type NewFileOptions } from 'bm-office-core/ooxml/blank'
import { PptxPresentation } from './src/parser'
export { PptxPresentation, type Input, type NewFileOptions }
export type * from 'bm-office-core/drawingml/types'
export { FontBook, canvasMeasurer } from 'bm-office-core/font/index'
export { pageToSvg } from 'bm-office-core/draw/svg'
export { slidePage, notesPage } from './src/draw'

export async function open(input: Input) {
  const { pkg, path } = await openPackage(input, 'pptx')
  return PptxPresentation.open(pkg, path)
}

export function newFile(options?: NewFileOptions) {
  const { tag, props } = fileDefaults(options)
  return blankPptx({ lang: tag, props })
}

export async function create(options?: NewFileOptions) {
  return open(await newFile(options))
}
