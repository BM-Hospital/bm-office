import { defineExtension } from 'bm-office-core/extensions'
import { openPackage, type Input } from 'bm-office-core/archive/open'
import { DocxDocument, newFile, type NewFileOptions } from './index'
import { readDocxComments } from './src/comments'

export * from './index'
export type { DocxComments } from './src/comments'

export async function open(input: Input) {
  const { pkg, path } = await openPackage(input, 'docx')
  return DocxDocument.open(pkg, path, readDocxComments)
}

export async function create(options?: NewFileOptions) {
  return open(await newFile(options))
}

export const WordComments = /* @__PURE__ */ defineExtension({
  format: 'docx',
  name: 'comments',
  setup:
    ({ pkg, path }) =>
    async () =>
      (await readDocxComments(pkg, path, await pkg.rels(path))).list(),
})
