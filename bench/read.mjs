// Rolldown maps @core to one source tree per build.
import { BufferSource } from '@core/source'
import { ZipArchive } from '@core/zip'
import { OpcPackage } from '@core/opc'
import { Converter, DocxDocument } from '@core/docx/parser'
import { XlsxWorkbook } from '@core/xlsx/workbook'
import { PptxPresentation } from '@core/pptx/parser'

export async function read(bytes) {
  const pkg = new OpcPackage(await ZipArchive.open(new BufferSource(bytes)))
  const { path, kind } = await pkg.mainPart()
  if (kind === 'docx') {
    const doc = await DocxDocument.open(pkg, path)
    const blocks = []
    await doc.stream({
      onBlocks(batch) {
        blocks.push(...batch)
      },
      onMeta() {},
    })
    return blocks
  }
  if (kind === 'xlsx') {
    const workbook = await XlsxWorkbook.open(pkg, path)
    await workbook.loadSheet(0, () => {})
    return (await workbook.block(0, 0, 2000)).rows
  }
  const deck = await PptxPresentation.open(pkg, path)
  const slides = []
  for (let i = 0; i < deck.meta.count; i++) slides.push(await deck.slide(i))
  return slides
}

// Exercise the real in-memory operations, excluding ZIP open and fixture generation.
export async function prepare(bytes, label) {
  const [kind, size] = label.split('-')
  const count = Number(size)
  const pkg = new OpcPackage(await ZipArchive.open(new BufferSource(bytes)))
  const { path } = await pkg.mainPart()
  const indices = Array.from({ length: count }, (_, i) => i)
  if (kind === 'marks') {
    const doc = await DocxDocument.open(pkg, path)
    const events = ['commentRangeStart', 'commentRangeEnd'].flatMap((n) =>
      indices.map((i) => ({ n, a: { id: String(i) }, c: [], t: '' })),
    )
    return () => {
      const converter = new Converter(doc.styles, doc.numbering, doc.theme, doc.rels, { comment: (id) => id })
      const blocks = []
      for (const event of events) converter.blocks(event, blocks)
      return [...converter.seen]
    }
  }
  const book = await XlsxWorkbook.open(pkg, path)
  book.sheets.splice(
    0,
    book.sheets.length,
    ...indices.map((index) => ({
      name: 'Tab' + index,
      index,
      hidden: false,
      path: 'xl/worksheets/tab' + index + '.xml',
    })),
  )
  const tabs = indices.map((i) => '<sheet name="Tab' + i + '"/>').join('')
  const names = indices.map((i) => '<definedName name="local" localSheetId="' + i + '">1</definedName>').join('')
  pkg.setPart(path, '<workbook><sheets>' + tabs + '</sheets><definedNames>' + names + '</definedNames></workbook>')
  return async () => {
    await book.loadNames()
    return book.names.get('local').map((n) => n.local)
  }
}
