// Run with node tests/word-controller.mjs. Mount a plain host without the docs UI.
import assert from 'node:assert/strict'
import { chromium } from 'playwright-core'
import { createServer } from 'vite'

const server = await createServer({
  configFile: false,
  optimizeDeps: { include: ['react', 'react-dom', 'react-dom/client', 'react/jsx-dev-runtime', 'react/jsx-runtime'] },
  cacheDir: '.cache/word-vite',
  resolve: { tsconfigPaths: true },
  server: { host: '127.0.0.1', port: 5188 },
  plugins: [
    {
      name: 'test-word',
      configureServer(server) {
        server.middlewares.use('/host', (_, res) => {
          res.setHeader('content-type', 'text/html')
          res.end(
            '<!doctype html><link rel="icon" href="data:,"><div id="app" style="height:720px"></div><button id="outside">outside</button>',
          )
        })
      },
    },
  ],
})
await server.listen()
let browser
try {
  browser = await chromium.launch({ channel: 'chrome' })
  const page = await browser.newPage()
  const errors = []
  page.on('pageerror', (e) => errors.push(e.message))
  await page.goto(server.resolvedUrls.local[0] + 'host')
  await page.evaluate(async () => {
    const { mount } = await import('/packages/editor/index.ts')
    const src = new File([String.raw`{\rtf1\ansi\pard First <#KE{\b Y;}> <#KEY;>\par\pard End\par}`], 'test.rtf', {
      type: 'application/rtf',
    })
    const viewer = mount(document.getElementById('app'), {
      src,
      name: src.name,
      editable: true,
      onSave: async (file) => {
        window.out = await file.text()
      },
    })
    window.ctl = viewer.controller
    window.changes = 0
    window.off = window.ctl.onChange(() => {
      window.changes++
    })
    window.img = async (color) => {
      const c = document.createElement('canvas')
      c.width = 80
      c.height = 60
      const g = c.getContext('2d')
      g.fillStyle = color
      g.fillRect(0, 0, 80, 60)
      return new Promise((r) => c.toBlob(r))
    }
  })
  await page.locator('.de-pages[contenteditable=true]').waitFor()
  const text = () => page.evaluate(() => window.ctl.getText())
  assert((await text()).includes('First <#KEY;> <#KEY;>'))
  assert.equal(await page.evaluate(() => window.ctl.replaceText('<#KEY;>', 'changed')), 2)
  assert((await text()).includes('First changed changed'))
  await page.evaluate(() => window.ctl.undo())
  assert((await text()).includes('First <#KEY;> <#KEY;>'))
  await page.evaluate(() => window.ctl.redo())
  assert((await text()).includes('First changed changed'))
  await page.locator('.de-pages').getByText('End', { exact: true }).first().click()
  await page.keyboard.press('End')
  await page.locator('#outside').click()
  await page.evaluate(() => window.ctl.insertText(' Host'))
  assert((await text()).includes('End Host'))
  await page.evaluate(async () => window.ctl.insertImage(await window.img('red')))
  await page.locator('.de-pages img').first().click()
  await page.locator('#outside').click()
  const images = await page.evaluate(() => window.ctl.getImages())
  assert.deepEqual([images[0].width, images[0].height], [60, 45])
  assert.equal(images.length, 1)
  assert(images[0].selected)
  const inserted = await page.evaluate(() => window.ctl.getRTF())
  assert.equal(await page.evaluate(() => window.out), undefined)
  assert(await page.evaluate(() => window.ctl.snapshot().dirty))
  await page.evaluate(async (id) => window.ctl.replaceImage(id, await window.img('blue')), images[0].id)
  assert.notEqual(await page.evaluate(() => window.ctl.getRTF()), inserted)
  await page.evaluate(() => window.ctl.save())
  const saved = await page.evaluate(() => window.out)
  assert(saved.includes('\\pngblip') && saved.includes('Host'))
  await page.evaluate(() => window.ctl.undo())
  assert.equal(await page.evaluate(() => window.ctl.getImages().length), 1)
  await page.evaluate(() => window.ctl.undo())
  assert.equal(await page.evaluate(() => window.ctl.getImages().length), 0)
  assert(await page.evaluate(() => window.changes > 0))
  await page.evaluate(() => window.off())
  const before = await page.evaluate(() => window.changes)
  const rtf = String.raw`{\rtf1\ansi Hello\par}`
  await page.evaluate((raw) => window.ctl.setRTF(raw), rtf)
  assert.equal(await page.evaluate(() => window.ctl.getImages().length), 0)
  assert((await text()).includes('Hello'))
  assert.equal(await page.evaluate(() => window.ctl.getRTF()), rtf)
  assert.equal(await page.evaluate(() => window.ctl.replaceText('Hello', 'World')), 1)
  assert((await page.evaluate(() => window.ctl.getRTF())).includes('World'))
  assert.equal(await page.evaluate(() => window.changes), before)
  assert.deepEqual(errors, [])
  console.log('Word controller OK')
} finally {
  await browser?.close()
  await server.close()
}
