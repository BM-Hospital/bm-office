import { MAX_COL } from '../packages/excel/src/limits'
import { create as createWord } from 'bm-office/word'
import { WordText } from 'bm-office/word/text'
import { readFile } from 'node:fs/promises'
import { expect, it } from 'vitest'
import { create, open as openBook, XlsxEditor } from 'bm-office/excel'
import { open } from 'bm-office/powerpoint'
import { createOffice } from 'bm-office'
import { SlideText } from 'bm-office/powerpoint/text'
import { rewriteFor } from '../packages/excel/src/edit/follow'
import { cellValidation, shiftValidations } from '../packages/excel/src/data/validation'

async function sheet() {
  const book = await create()
  await book.loadSheet(0, () => {})
  return { book, editor: new XlsxEditor(book) }
}

it('#882 keeps PowerPoint soft breaks through setText and save', async () => {
  const deck = await open(await readFile('docs/public/demo/ke-hoach.pptx'))
  const shape = (await deck.slide(0)).els.find((el) => el.t === 'shape' && el.text && el.sid !== undefined)
  if (shape?.t !== 'shape' || shape.sid === undefined) throw Error('No text shape')
  await deck.setText(0, shape.sid, [{ runs: [{ text: 'North\u000bSouth\r\nEast\rWest' }] }])
  const doc = await createOffice({ extensions: [SlideText] }).open(await deck.save())
  expect(await doc.slideText()).toContain('North\nSouth\nEast\nWest')
})

it.each(['deleteRows', 'deleteCols'] as const)('#711 clears spill cells after %s and restores on undo', async (op) => {
  const { book, editor } = await sheet()
  await editor.setCells(0, [{ r: 1, c: 1, input: '=SEQUENCE(3,3)' }])
  expect((await book.cell(0, 2, 2))?.value).toBe('5')
  await editor.sheetOp(0, { op, at: 1, n: 1 })
  expect((await book.cell(0, 1, 1))?.value ?? '').toBe('')
  editor.undo()
  expect((await book.cell(0, 2, 2))?.value).toBe('5')
})
it('#420 provides the array origin without exposing a hidden formula', async () => {
  const { book, editor } = await sheet()
  await editor.setCells(0, [{ r: 1, c: 1, input: '=SEQUENCE(3,3)' }])
  expect(await book.cell(0, 2, 2)).toMatchObject({ filled: { r: 1, c: 1, formula: '=SEQUENCE(3,3)', spills: true } })
  expect(await book.cell(0, 2, 2, false)).not.toHaveProperty('filled')
  book.hides = (_d, key) => key === MAX_COL + 1
  expect(await book.cell(0, 2, 2)).not.toHaveProperty('filled')
})
it('#420 decodes validation prompts only when enabled', () => {
  const rule = {
    a: { type: 'list', prompt: 'First_x000D__x000A_Second', promptTitle: 'Title', showInputMessage: '1' },
    ranges: [],
  }
  expect(cellValidation(rule, 0, 0)).toMatchObject({ prompt: { text: 'First\nSecond', title: 'Title' } })
  rule.a.showInputMessage = '0'
  expect(cellValidation(rule, 0, 0)).not.toHaveProperty('prompt')
})

it.each(['row', 'col'] as const)('#544 keeps relative rules on deletion along %s', (axis) => {
  const f = axis === 'row' ? 'B2>B1' : 'B2>A2'
  const rule = { ranges: [{ r0: 1, c0: 1, r1: 8, c1: 8 }], a: { type: 'custom' }, f1: f }
  for (const at of [1, 0]) {
    const shift = { axis, at, delta: -1 }
    const rw = rewriteFor({ kind: 'shift', sheet: 'S', shift })
    const expected = at === 1 ? f : axis === 'row' ? 'B1>#REF!' : 'A2>#REF!'
    expect(rw.place('B2:I9', 'S', 'rule', false, false, true)[0].formula(f)).toBe(expected)
    expect(shiftValidations([rule], 'S', shift)[0].f1).toBe(expected)
  }
})

it('#834 validates typed formulas at the Excel boundaries', async () => {
  const { editor, book } = await sheet()
  const invalid = [
    { r: 0, c: 0, input: '5' },
    { r: 0, c: 1, input: '="' + 'x'.repeat(256) + '"' },
  ]
  await expect(editor.setCells(0, invalid, { validate: true })).rejects.toThrow(/255/)
  expect(await book.cell(0, 0, 0)).toBeUndefined()
  const check = (input: string) => editor.refused(0, [{ r: 0, c: 0, input }], { validate: true })
  for (const [n, build] of [
    [255, (n: number) => '="' + 'a'.repeat(n) + '"'],
    [255, (n: number) => '=SUM(' + Array(n).fill(1).join(',') + ')'],
    [64, (n: number) => '=' + 'ABS('.repeat(n) + '1' + ')'.repeat(n)],
    [8192, (n: number) => '=1' + ' '.repeat(n - 2)],
  ] as const) {
    expect(await check(build(n))).toBeNull()
    expect(await check(build(n + 1))).toMatchObject({ r: 0, c: 0 })
  }
  expect(await check("'=" + 'x'.repeat(9000))).toBeNull()
})

it('#544 persists conditional formats and validation rules after deleting the first two rows of a range', async () => {
  const fixture = await create()
  const path = fixture.sheets[0].path
  fixture.pkg.setPart(
    path,
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/><conditionalFormatting sqref="B2:B8"><cfRule type="expression" priority="1"><formula>B2&gt;B1</formula></cfRule></conditionalFormatting><dataValidations count="1"><dataValidation type="custom" sqref="C2:C8"><formula1>C2&gt;C1</formula1></dataValidation></dataValidations></worksheet>',
  )
  const book = await openBook(
    await fixture.pkg.save('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'),
  )
  await book.loadSheet(0, () => {})
  const editor = new XlsxEditor(book)
  await editor.sheetOp(0, { op: 'deleteRows', at: 1, n: 2 })
  const copy = await openBook(await editor.save())
  const xml = (await copy.pkg.text(path)).replaceAll('&gt;', '>')
  expect(xml).toContain('<formula>B2>B1</formula>')
  expect(xml).toContain('<formula1>C2>C1</formula1>')
  expect(xml).toContain('sqref="C2:C6"')
})

it('preserves positional tabs and discretionary hyphens in WordText', async () => {
  const doc = await createWord()
  doc.pkg.setPart(
    doc.mainPath,
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>One</w:t><w:ptab/><w:t>re</w:t><w:softHyphen/><w:t>read</w:t></w:r></w:p></w:body></w:document>',
  )
  const data = await doc.pkg.save('application/vnd.openxmlformats-officedocument.wordprocessingml.document')
  const word = await createOffice({ extensions: [WordText] }).open(data)
  expect(await word.text()).toBe('One\tre\u00adread')
})

it('#544 does not repair an absolute reference into a deleted row', () => {
  const rw = rewriteFor({ kind: 'shift', sheet: 'S', shift: { axis: 'row', at: 1, delta: -1 } })
  const rule = rw.place('B2:B10', 'S', 'rule', false, false, true)[0]
  expect(rule.formula('B2>B1+$C$2')).toBe('B2>B1+#REF!')
})
