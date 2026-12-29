import { readFile } from 'node:fs/promises'
import { createOffice, defineExtension } from 'bm-office'
import { WordText } from 'bm-office/word/text'
import { ExcelRows } from 'bm-office/excel/rows'
import { SlideText } from 'bm-office/powerpoint/text'
import { create } from 'bm-office/excel'
import { expect, it, vi } from 'vitest'

const sample = (name: string) => readFile(new URL('../docs/public/demo/' + name, import.meta.url))

it('selects only matching extensions, with per-document state and discriminated types', async () => {
  const setup = vi.fn(() => {
    let count = 0
    return () => ++count
  })
  const counter = defineExtension({ format: 'docx', name: 'count', setup })
  const office = createOffice({ extensions: [WordText, ExcelRows, SlideText, counter] })
  const deck = await office.open(await sample('ke-hoach.pptx'))
  if (deck.kind !== 'pptx') throw Error('Expected a presentation')
  expect(await deck.slideText()).toContain('Khu vườn thư viện')
  await expect(deck.slideText(1)).rejects.toThrow(RangeError)
  expect(setup).not.toHaveBeenCalled()
  const data = await sample('ban-tin.docx')
  const word = await office.open(data)
  if (word.kind !== 'docx') throw Error('Expected a document')
  expect(Object.keys(word)).toEqual(['kind', 'text', 'count'])
  expect(await word.text()).toContain('Một góc xanh trong phố')
  expect(word.count()).toBe(1)
  expect(word.count()).toBe(2)
  const another = await office.open(data)
  if (another.kind !== 'docx') throw Error('Expected a document')
  expect(another.count()).toBe(1)
  const book = await office.open(await sample('chi-phi.xlsx'))
  if (book.kind !== 'xlsx') throw Error('Expected a workbook')
  expect((await book.rows())[2].cells.map((c) => c.value)).toEqual(['Cây giống', 24, 15000, 360000])
  await expect(book.rows(-1)).rejects.toThrow(RangeError)
})

it('rejects collisions, unsupported files and invalid data', async () => {
  expect(() => createOffice({ extensions: [WordText, WordText] })).toThrow(/Duplicate/)
  expect(() => createOffice({ extensions: [{ ...WordText, name: 'then' }] })).toThrow(/Invalid/)
  const office = createOffice({ extensions: [WordText] })
  await expect(office.open(await sample('chi-phi.xlsx'))).rejects.toThrow(/xlsx/)
  await expect(office.open(new Uint8Array())).rejects.toThrow()
})

it('reads sparse worksheet coordinates, cached formulas, inline and shared strings', async () => {
  const book = await create()
  const pkg = book.pkg
  pkg.setPart(
    'xl/worksheets/sheet1.xml',
    `<worksheet><sheetData><row r="999999">
    <c r="B999999" t="inlineStr"><is><r><t>A</t></r><rPh><t>ignored</t></rPh><r><t>B</t></r></is></c>
    <c t="b"><v>1</v></c><c><f>1+2</f><v>3</v></c><c><f>NOW()</f></c>
    <c r="XFD999999" t="s"><v>0</v></c></row></sheetData></worksheet>`,
  )
  pkg.setPart('xl/sharedStrings.xml', '<sst><si><t>shared_x0020_text</t></si></sst>')
  await pkg.addRel(
    book.mainPath,
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings',
    'xl/sharedStrings.xml',
  )
  const file = await pkg.save('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
  const doc = await createOffice({ extensions: [ExcelRows] }).open(file)
  expect(await doc.rows()).toEqual([
    {
      index: 999998,
      cells: [
        { column: 1, value: 'AB' },
        { column: 2, value: true },
        { column: 3, value: 3 },
        { column: 4, value: null },
        { column: 16383, value: 'shared text' },
      ],
    },
  ])
})
