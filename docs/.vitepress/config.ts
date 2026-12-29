import { fileURLToPath } from 'node:url'
import { defineConfig } from 'vitepress'

const base = process.env.DOCS_BASE || '/'

export default defineConfig({
  base,
  outDir: 'dist',
  lang: 'vi-VN',
  title: 'BM Office',
  description: 'Mở, chỉnh sửa và lưu Word, Excel và PowerPoint trên trình duyệt. Hỗ trợ nhập RTF.',
  head: [['link', { rel: 'icon', href: base + 'bm.svg' }]],
  vite: {
    worker: { format: 'es' },
    resolve: {
      tsconfigPaths: true,
      // Load the live editor even on a fresh checkout without a library build.
      alias: { 'bm-office/editor': fileURLToPath(new URL('../../packages/editor/index.ts', import.meta.url)) },
    },
  },
  themeConfig: {
    logo: '/bm.svg',
    nav: [
      { text: 'Hướng dẫn', link: '/guide' },
      { text: 'Playground', link: '/playground' },
    ],
    outline: { label: 'Trên trang này' },
    darkModeSwitchLabel: 'Giao diện',
  },
})
