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
  await import('./test-editor.mjs')
} finally {
  await server.close()
}
