import { readFile } from 'node:fs/promises'
import { expect, test } from 'vitest'
import { preview } from './.vitepress/preview'

test.each([
  ['ban-tin.docx', 'Một góc xanh trong phố'],
  ['chi-phi.xlsx', '1,233,000'],
  ['ke-hoach.pptx', 'Khu vườn thư viện'],
])('renders an SVG print preview of %s', async (name, expected) => {
  const data = await readFile(new URL('./public/demo/' + name, import.meta.url))
  const viewer = await preview(name.slice(-4), new Blob([data]))
  expect(viewer.count).toBe(1)
  const svg = await viewer.render(0)
  expect(svg).toMatch(/^<svg /)
  expect(svg.replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ')).toContain(expected)
})

test('rejects an invalid spreadsheet', async () => {
  await expect(preview('xlsx', new Blob(['invalid']))).rejects.toThrow()
})
