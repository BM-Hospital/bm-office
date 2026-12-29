import { expect, it, vi } from 'vitest'
import * as word from 'bm-office/word'
import * as excel from 'bm-office/excel'
import * as powerpoint from 'bm-office/powerpoint'
import { Converter } from '../packages/word/src/parser'
import { parseXml } from '../packages/core/src/xml/parser'
import { pmlSlideXml } from '../packages/powerpoint/src/presentation-xml'
import { relsPathFor } from '../packages/core/src/archive/opc'
import { MAX_READ_POINTS } from '../packages/core/src/charts/chart'

it('preserves comment order, duplicate starts, closures and re-openings', async () => {
  const doc = await word.create()
  const converter = new Converter(doc.styles, doc.numbering, doc.theme, doc.rels, { comment: (id) => id })
  const blocks: word.Block[] = []
  for (const [action, id] of [
    ['Start', 'a'],
    ['Start', 'b'],
    ['Start', 'a'],
    ['End', 'a'],
    ['Start', 'a'],
  ]) {
    converter.blocks(parseXml('<commentRange' + action + ' id="' + id + '"/>')!, blocks)
  }
  converter.blocks(parseXml('<p><r><t>ok</t></r></p>')!, blocks)
  expect(blocks[0]).toMatchObject({ runs: [{ cm: ['b', 'a'] }] })
})

it('retains object indices and custom note marks in mixed runs', async () => {
  const doc = await word.create()
  doc.pkg.setPart(
    doc.mainPath,
    '<document><body><p><r><t>intro</t><footnoteReference id="1" customMarkFollows="1"/><t>* more</t><endnoteReference id="2"/></r></p></body></document>',
  )
  const all: word.Block[] = []
  const reopened = await word.open(await doc.pkg.save('application/zip'))
  await reopened.stream({ onMeta() {}, onBlocks: (blocks) => all.push(...blocks) })
  const refs = (all[0] as word.Paragraph).runs.filter((r) => r.t === 'ref')
  expect(refs.map((r) => r.src?.[2])).toEqual([0, 1])
  expect(refs[0]).toMatchObject({ own: '*' })
})

it('maps local names after reordering sheets and ignores non-worksheet names', async () => {
  const book = await excel.create()
  book.sheets.push({ ...book.sheets[0], index: 1, name: 'Sales', path: 'xl/worksheets/sheet2.xml' })
  book.pkg.setPart(
    book.mainPath,
    '<workbook><sheets><sheet name="SALES"/><sheet name="Chart"/><sheet name="Sheet1"/></sheets><definedNames><definedName name="x" localSheetId="0">1</definedName><definedName name="y" localSheetId="1">2</definedName><definedName name="z" localSheetId="2">3</definedName></definedNames></workbook>',
  )
  await book.loadNames()
  expect(book.names.get('x')?.[0].local).toBe(1)
  expect(book.names.has('y')).toBe(false)
  expect(book.names.get('z')?.[0].local).toBe(0)
  expect(await book.tabColors(['missing', book.sheets[0].path])).toEqual([null, null])
})

it('accounts for chart points only once across concurrent reads and re-reads', async () => {
  const deck = await powerpoint.create()
  const path = deck.meta.slides[0].path
  const frame =
    '<p:graphicFrame><p:xfrm><a:off x="0" y="0"/><a:ext cx="1000" cy="1000"/></p:xfrm><a:graphic><a:graphicData uri="chart"><c:chart r:id="rId99"/></a:graphicData></a:graphic></p:graphicFrame>'
  deck.pkg.setPart(path, pmlSlideXml(frame.repeat(2)))
  deck.pkg.setPart(
    relsPathFor(path),
    '<Relationships><Relationship Id="rId99" Type="test/chart" Target="../charts/chart1.xml"/></Relationships>',
  )
  deck.meta.slides.push({ ...deck.meta.slides[0], index: 1 })
  deck.meta.count = 2
  // Sparse values simulate a large cached chart without constructing a large XML part.
  const values: number[] = []
  values.length = MAX_READ_POINTS / 2
  vi.spyOn(deck as unknown as { chart: () => Promise<unknown> }, 'chart').mockResolvedValue({
    groups: [{ series: [{ values, cats: [] }] }],
  })
  const slides = await Promise.all([deck.slide(0), deck.slide(1)])
  const counts = slides.map((s) => s.els.filter((el) => el.t === 'chart').length)
  expect([...counts].sort()).toEqual([0, 2])
  const winner = counts.indexOf(2)
  expect((await deck.slide(winner)).els.filter((el) => el.t === 'chart')).toHaveLength(2)
  expect((await deck.slide(1 - winner)).els.filter((el) => el.t === 'chart')).toHaveLength(0)
})
