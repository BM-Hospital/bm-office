import assert from 'node:assert/strict'
import { chromium } from 'playwright-core'
import { createOffice } from 'bm-office'
import { WordText } from 'bm-office/word/text'
import { open, readDocx } from 'bm-office/word'
import { toDocx, toRtf } from 'bm-office/word/rtf'
import { ExcelRows } from 'bm-office/excel/rows'
import { SlideText } from 'bm-office/powerpoint/text'

function floatingRtf() {
  const png = Buffer.from(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/aZkAAAAASUVORK5CYII=',
    'base64',
  ).toString('hex')
  return Buffer.from(
    String.raw`{\rtf1\ansi\pard{\shp{\*\shpinst\shpleft-945\shptop-270\shpright1380\shpbottom2010\shpbxcolumn\shpbxignore\shpbypara\shpbyignore\shpwr3\shpfblwtxt0{\sp{\sn shapeType}{\sv 75}}{\sp{\sn posrelh}{\sv 2}}{\sp{\sn posrelv}{\sv 2}}{\sp{\sn pib}{\sv {\pict\pngblip\picwgoal1440\pichgoal1440 ${png}}}}}}AnchorTest\par}`,
  )
}

const office = createOffice({ extensions: [WordText, ExcelRows, SlideText] })
const browser = await chromium.launch({ channel: 'chrome' })
try {
  const page = await browser.newPage({ viewport: { width: 1280, height: 800 } })
  page.setDefaultTimeout(20000)
  const errors = []
  page.on('pageerror', (error) => errors.push(error.message))
  const base = process.env.EDITOR_URL ?? 'http://127.0.0.1:5173'
  await page.goto(base + '/playground')
  const root = page.locator('.de-root')
  async function save(ext) {
    await page.getByRole('status').filter({ hasText: 'Chưa lưu' }).first().waitFor()
    const result = page.waitForEvent('download')
    await page.keyboard.press('Control+s')
    const file = await result
    assert(file.suggestedFilename().endsWith(ext))
    const bytes = await new Response(await file.createReadStream()).arrayBuffer()
    await page.locator('.state').filter({ hasText: 'Chưa lưu' }).waitFor({ state: 'hidden' })
    if (ext === '.rtf') {
      assert.equal(new TextDecoder().decode(bytes.slice(0, 6)), '{\\rtf1')
      return office.open(await toDocx(bytes))
    }
    return office.open(bytes)
  }
  async function downloadAs(ext) {
    await root.getByText('Tệp', { exact: true }).first().click()
    const download = page.waitForEvent('download')
    await page.getByText(ext, { exact: true }).last().click()
    const file = await download
    assert(file.suggestedFilename().endsWith(ext))
    return new Uint8Array(await new Response(await file.createReadStream()).arrayBuffer())
  }
  const text = root.locator('[contenteditable=true]').first()
  await text.waitFor()
  await text.click()
  await page.keyboard.press('End')
  await page.keyboard.type('WordCheck')
  assert((await (await save('.docx')).text()).includes('WordCheck'))
  assert((await (await office.open(await toDocx(await downloadAs('.rtf')))).text()).includes('WordCheck'))
  console.log('DOCX edit + reopen OK')
  const original = Buffer.from(String.raw`{\rtf1\ansi Hello \b World\b0\par}`)
  await page.locator('.studio > .tools input[type=file]').setInputFiles({
    name: 'note.rtf',
    mimeType: 'application/rtf',
    buffer: original,
  })
  await root.getByText('Hello', { exact: false }).first().waitFor()
  assert.deepEqual(Buffer.from(await downloadAs('.rtf')), original)
  await root.getByText('Hello', { exact: false }).first().click()
  await page.keyboard.press('End')
  await page.keyboard.type('RTFCheck')
  assert((await (await save('.rtf')).text()).includes('Hello WorldRTFCheck'))
  assert((await (await office.open(await downloadAs('.docx'))).text()).includes('Hello WorldRTFCheck'))
  console.log('RTF original, edit + reopen RTF and DOCX OK')

  const floating = floatingRtf()
  const roundTrip = await toDocx(await toRtf(await toDocx(floating)))
  const picture = async (docx) => (await readDocx(await open(docx))).blocks[0].runs[0]
  const initial = await picture(roundTrip)
  assert.equal(initial.fl.wrap, 'none')
  assert.deepEqual(
    [initial.fl.hRel, initial.fl.x, initial.fl.vRel, initial.fl.y],
    ['column', -47.25, 'paragraph', -13.5],
  )
  await page.locator('.studio > .tools input[type=file]').setInputFiles({
    name: 'floating.rtf',
    mimeType: 'application/rtf',
    buffer: floating,
  })
  const logo = root.locator('.de-float-picture').first()
  await logo.waitFor()
  const line = root.getByText('AnchorTest', { exact: true }).first()
  const before = await logo.boundingBox()
  const firstLine = await line.boundingBox()
  assert(firstLine.y >= before.y && firstLine.y < before.y + before.height)
  await page.mouse.move(before.x + 20, before.y + 20)
  await page.mouse.down()
  await page.mouse.move(before.x + 120, before.y + 80, { steps: 6 })
  await page.mouse.up()
  const at = async (dx, dy) => {
    await page.waitForFunction(
      ({ x, y }) => {
        const box = document.querySelector('.de-float-picture')?.getBoundingClientRect()
        return box && Math.abs(box.x - x) < 1 && Math.abs(box.y - y) < 1
      },
      { x: before.x + dx, y: before.y + dy },
    )
  }
  await at(100, 60)
  await page.keyboard.press('Control+z')
  await at(0, 0)
  await page.keyboard.press('Control+y')
  await at(100, 60)
  assert.equal((await line.boundingBox()).y, firstLine.y)
  const bounds = await logo.evaluate((el) => {
    const page = el.closest('[data-setup]')
    const rect = page.getBoundingClientRect()
    const scale = rect.width / JSON.parse(page.dataset.setup).w
    const img = el.getBoundingClientRect()
    return [(img.x - rect.x) / scale, (img.y - rect.y) / scale]
  })
  for (const file of [await downloadAs('.docx'), await toDocx(await downloadAs('.rtf'))]) {
    const { fl, w, h } = await picture(file)
    assert.deepEqual([fl.wrap, fl.hRel, fl.vRel, w, h], ['none', 'page', 'page', initial.w, initial.h])
    assert(Math.abs(fl.x - bounds[0]) < 0.1 && Math.abs(fl.y - bounds[1]) < 0.1)
  }
  console.log('Floating RTF picture drag, undo, redo and reopen DOCX/RTF OK')
  const nested = Buffer.from(String.raw`{\rtf1\ansi\trowd\cellx8400\pard\intbl Outer\par
\pard\intbl\itap2 Count\nestcell\pard\intbl\itap2 01\nestcell{\*\nesttableprops\trowd\clbrdrt\brdrs\brdrw10\cellx2800\cellx7200\nestrow}
\pard\intbl\itap2 Next\nestcell\pard\intbl\itap2 02\nestcell{\*\nesttableprops\trowd\cellx2800\cellx7200\nestrow}
\pard\intbl\itap1 End\cell\row}`)
  await page.locator('.studio > .tools input[type=file]').setInputFiles({
    name: 'table.rtf',
    mimeType: 'application/rtf',
    buffer: nested,
  })
  const table = root.locator('.de-pages table table').first()
  const tableCell = table.locator('td').nth(1)
  await tableCell.click()
  await page.keyboard.press('End')
  await page.keyboard.type('Edited')
  assert.equal(await tableCell.innerText(), '01Edited')
  await table.hover()
  const grip = table.locator('..').locator(':scope > .de-table-resize')
  const corner = await grip.boundingBox()
  const start = await table.boundingBox()
  await page.mouse.move(corner.x + corner.width / 2, corner.y + corner.height / 2)
  await page.mouse.down()
  await page.mouse.move(corner.x - 60, corner.y + 65, { steps: 5 })
  await page.mouse.up()
  const resized = await table.boundingBox()
  assert(resized.width < start.width - 50 && resized.height > start.height + 40)
  for (const file of [await downloadAs('.docx'), await toDocx(await downloadAs('.rtf'))]) {
    const { blocks } = await readDocx(await open(file))
    const inner = blocks.find((b) => b.t === 'tbl').rows[0].cells[0].blocks.find((b) => b.t === 'tbl')
    assert.equal(inner.rows.length, 2)
    assert.equal(inner.rows[0].cells[1].blocks[0].runs.map((r) => r.text).join(''), '01Edited')
    assert(inner.cols[0] + inner.cols[1] < 350 && inner.rows[0].h > 20)
    assert(inner.rows[0].cells[0].borders.t)
  }
  console.log('Nested cell edit, table corner resize and reopen DOCX/RTF OK')
  await page.getByRole('button', { name: 'Mở tệp mẫu Excel' }).click()
  const cell = root.getByText('Cây giống', { exact: true }).first()
  await cell.waitFor()
  await cell.click({ force: true })
  await page.keyboard.type('ExcelCheck')
  await page.keyboard.press('Enter')
  assert.equal((await (await save('.xlsx')).rows())[2].cells[0].value, 'ExcelCheck')
  console.log('XLSX edit + reopen OK')
  await page.getByRole('button', { name: 'Mở tệp mẫu PowerPoint' }).click()
  const title = root.getByText('Khu vườn thư viện', { exact: true }).last()
  await title.waitFor()
  await title.dblclick({ force: true })
  await text.waitFor()
  await page.keyboard.press('End')
  await page.keyboard.type('SlideCheck')
  await page.keyboard.press('Escape')
  assert((await (await save('.pptx')).slideText()).includes('SlideCheck'))
  console.log('PPTX edit + reopen OK')
  assert.deepEqual(errors, [])
} finally {
  await browser.close()
}
