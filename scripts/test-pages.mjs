import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import { chromium } from 'playwright-core'
import { preview } from 'vite'

const base = '/bm-office/'
const server = await preview({
  configFile: false,
  root: 'docs',
  base,
  build: { outDir: 'dist' },
  preview: { host: '127.0.0.1', port: 4411, strictPort: true },
})
try {
  process.env.EDITOR_URL = 'http://127.0.0.1:4411' + base.slice(0, -1)
  const browser = await chromium.launch({ channel: 'chrome' })
  try {
    const page = await browser.newPage({ permissions: ['clipboard-read', 'clipboard-write'] })
    const skill = readFileSync('docs/public/skills/bm-office/SKILL.md', 'utf8').replaceAll('\r\n', '\n')
    for (const locale of ['', 'en/']) {
      const root = process.env.EDITOR_URL + '/' + locale
      await page.goto(root)
      await page.locator('.office .ai').click()
      const copy = page.getByRole('button', { name: locale ? 'Copy SKILL.md' : 'Sao chép SKILL.md' })
      await copy.click()
      await page.getByText(locale ? 'Copied to clipboard' : 'Đã sao chép', { exact: true }).waitFor()
      assert.equal((await page.evaluate(() => navigator.clipboard.readText())).replaceAll('\r\n', '\n'), skill)
      const downloading = page.waitForEvent('download')
      await page.locator('a[download="SKILL.md"]').click()
      assert.equal(readFileSync(await (await downloading).path(), 'utf8').replaceAll('\r\n', '\n'), skill)
      await page.goto(root + 'guide.html')
      for (const id of ['editor', 'rtf', 'extensions', 'word', 'excel', 'powerpoint']) {
        assert.equal(await page.locator('#' + id).count(), 1, id)
      }
    }
    console.log('Vietnamese and English guides + SKILL.md OK')
  } finally {
    await browser.close()
  }
  await import('./test-editor.mjs')
} finally {
  await server.close()
}
