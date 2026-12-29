// Regression helper for the print/SVG APIs. The interactive Playground uses bm-office/editor.
import * as word from 'bm-office/word'
import * as excel from 'bm-office/excel'
import * as ppt from 'bm-office/powerpoint'
type Archive = { pkg: { zip: { bytes: (name: string) => Promise<Uint8Array> } } }
const readPart = (doc: Archive) => (name: string) => doc.pkg.zip.bytes(name)

export interface Preview {
  count: number
  render: (index: number) => Promise<string>
}

export async function preview(type: string, file: Blob): Promise<Preview> {
  if (type === 'docx') {
    const doc = await word.open(file)
    const pages = await word.docxPages(await word.readDocx(doc), {
      fonts: new word.FontBook([]).forPlatform(word.canvasMeasurer()),
      part: readPart(doc),
      limit: 500_000,
    })
    return {
      count: pages.length,
      render: async (i) => word.pageToSvg(pages[i], { words: true }),
    }
  }
  if (type === 'xlsx') {
    const book = await excel.open(file)
    const sheets = book.sheets.filter((sheet) => !sheet.hidden && !sheet.veryHidden).map((sheet) => sheet.index)
    const { pages } = await excel.workbookPages(
      book,
      sheets,
      {
        fonts: new excel.FontBook([]).forPlatform(excel.canvasMeasurer()),
        part: readPart(book),
        maxItems: 500_000,
      },
      (i) => i < 30,
    )
    return {
      count: pages.length,
      render: async (i) => excel.pageToSvg(pages[i], { words: true }),
    }
  }
  const deck = await ppt.open(file)
  const fonts = new ppt.FontBook([]).forPlatform(ppt.canvasMeasurer())
  return {
    count: deck.meta.count,
    async render(i) {
      const page = await ppt.slidePage(await deck.slide(i), { fonts, part: readPart(deck) })
      return ppt.pageToSvg(page, { words: true })
    },
  }
}
