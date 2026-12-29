import { expect, it } from 'vitest'
import { open, toDocx, toRtf } from 'bm-office/word/rtf'
import { parasToDocx, readDocx } from 'bm-office/word'
import { createOffice } from 'bm-office'
import { WordText } from 'bm-office/word/text'

it('converts Unicode, text formatting and paragraphs from RTF to an editable Word package', async () => {
  const rtf = new Blob([String.raw`{\rtf1\ansi\uc1 Xin \b ch\u224?o\b0\par BM Office}`])
  const docx = await toDocx(rtf)
  const doc = await createOffice({ extensions: [WordText] }).open(docx)
  expect(await doc.text()).toContain('Xin chào\nBM Office')
  const model = await open(await rtf.arrayBuffer())
  expect(await model.pkg.text(model.mainPath)).toContain('<w:b')
  await expect(toDocx(new Uint8Array([1, 2]))).rejects.toThrow(/RTF/)
})

it('round trips Vietnamese, surrogate pairs, control characters and formatting', async () => {
  const text = 'Tiếng Việt 👋 {ABC} ' + String.raw`\b0 \par` + '\tDòng 1\nDòng 2'
  const file = await parasToDocx([
    { align: 'center', runs: [{ text, set: { b: true, i: true, sz: 14, color: '#c81400', font: 'Arial' } }] },
    { runs: [{ text: 'Trang chủ', href: 'https://example.org/' }] },
  ])
  const rtf = await toRtf(file)
  expect(rtf.type).toBe('application/rtf')
  expect((await rtf.text()).startsWith('{\\rtf1')).toBe(true)
  const model = await open(rtf)
  const { blocks } = await readDocx(model)
  const p = blocks[0]
  if (p.t !== 'p') throw Error('Missing paragraph')
  expect(p.ps.align).toBe('center')
  expect(p.runs[0]).toMatchObject({ s: { b: true, i: true, sz: 14, color: '#c81400' } })
  expect(p.runs.map((r) => ('text' in r ? r.text : '')).join('')).toBe(text)
  expect(blocks[1]).toMatchObject({ runs: [{ text: 'Trang chủ', href: 'https://example.org/' }] })
})

it('embeds a PNG in the RTF and reads it back as a picture', async () => {
  const png = Buffer.from(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/aZkAAAAASUVORK5CYII=',
    'base64',
  )
  const file = await parasToDocx([{ runs: [{ text: '', picture: { ext: 'png', data: png, w: 32, h: 32 } }] }])
  const exported = await toRtf(file)
  expect(await exported.text()).toContain('\\pngblip')
  const model = await open(exported)
  const { blocks } = await readDocx(model)
  const p = blocks[0]
  if (p.t !== 'p' || p.runs[0]?.t !== 'img') throw Error('Missing picture')
  expect(Buffer.from(await model.pkg.zip.bytes(p.runs[0].target))).toEqual(png)
})

it('preserves table cells in row order and following paragraphs', async () => {
  const cell = (text: string) => ({ paras: [{ runs: [{ text }] }] })
  const file = await parasToDocx([
    {
      runs: [],
      table: {
        rows: [
          [cell('A'), cell('B')],
          [cell('C'), cell('D')],
        ],
      },
    },
    { runs: [{ text: 'Cuối bảng' }] },
  ])
  const { blocks } = await readDocx(await open(await toRtf(file)))
  const table = blocks[0]
  if (table.t !== 'tbl') throw Error('Missing table')
  expect(table.rows.map((row) => row.cells.map((c) => c.blocks[0])).flat()).toMatchObject(
    ['A', 'B', 'C', 'D'].map((text) => ({ runs: [{ text }] })),
  )
  expect(blocks.at(-1)).toMatchObject({ runs: [{ text: 'Cuối bảng' }] })
})
