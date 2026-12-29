import { expect, it } from 'vitest'
import * as word from 'bm-office/word'
import * as excel from 'bm-office/excel'
import * as powerpoint from 'bm-office/powerpoint'
import { mergePs } from '../packages/word/src/styles'

it('round trips Unicode text through the Word writer', async () => {
  const text = 'Công ty & đối tác <2026>'
  const doc = await word.open(await word.parasToDocx(word.textToParas(text)))
  await word.readDocx(doc)
  const copy = await word.open(await (await word.saveDocx(doc)).arrayBuffer())
  expect(JSON.stringify(await word.readDocx(copy))).toContain(text)
})

it('merges tab stops at the same twip with the later style winning', () => {
  const a = { pos: 12, a: 'left' as const }
  const b = { pos: 12.01, a: 'right' as const }
  expect(mergePs({ tabs: [a] }, undefined, { tabs: [b] }).tabs).toEqual([b])
})

it('persists spreadsheet edits and formulas', async () => {
  const book = await excel.create()
  await book.loadSheet(0, () => {})
  const editor = new excel.XlsxEditor(book)
  await editor.setCells(0, [
    { r: 0, c: 0, input: '21' },
    { r: 0, c: 1, input: '=A1*2' },
  ])
  const saved = await excel.open(new Uint8Array(await (await editor.save()).arrayBuffer()))
  await saved.loadSheet(0, () => {})
  expect((await saved.block(0, 0, 1)).rows[0].cells.map((cell) => cell[1])).toEqual(['21', '42'])
})

it('limits column conversion and respects General format width', () => {
  expect(excel.colName(Infinity)).toBe('')
  expect(excel.colName(16383)).toBe('XFD')
  expect(excel.formatGeneral(-99999999999)).toBe('-99999999999')
  expect(excel.formatGeneral(1e11)).toContain('E')
  expect(excel.formatGeneral(-1234, 4)).toBe('####')
})

it('saves and reopens a new slide deck', async () => {
  const deck = await powerpoint.create()
  expect(deck.meta.count).toBe(1)
  const copy = await powerpoint.open(await deck.save())
  expect(await copy.slide(0)).toMatchObject({ els: expect.any(Array) })
})

it('rejects cross-format and invalid input', async () => {
  await expect(word.open(await excel.newFile())).rejects.toThrow(/Expected docx/)
  await expect(excel.open(await powerpoint.newFile())).rejects.toThrow(/Expected xlsx/)
  await expect(powerpoint.open(await word.newFile())).rejects.toThrow(/Expected pptx/)
  await expect(word.open(new Uint8Array(8))).rejects.toThrow()
})
