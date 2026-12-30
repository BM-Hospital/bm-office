import { fileURLToPath } from 'node:url'
import { version } from '../../package.json'
import { defineConfig, type DefaultTheme } from 'vitepress'

const base = process.env.DOCS_BASE || '/'

const github = 'https://github.com/BM-Hospital/bm-office'
const npm = 'https://www.npmjs.com/package/bm-office'
function navigation(en: boolean): DefaultTheme.Config {
  const root = en ? '/en/' : '/'
  const guide = { text: en ? 'Guide' : 'Hướng dẫn', link: root + 'guide' }
  const skill = { text: 'SKILL.md', link: root + 'skill' }
  const play = { text: 'Playground', link: root + 'playground' }
  return {
    nav: [
      guide,
      play,
      skill,
      { text: 'npm', link: npm },
      { text: 'v' + version, link: github + '/releases/tag/v' + version },
    ],
    sidebar: [
      { text: en ? 'Get started' : 'Bắt đầu', items: [guide, play, skill] },
      {
        text: en ? 'API by format' : 'API theo định dạng',
        items: [
          ['Word · DOCX', 'word'],
          ['RTF ↔ DOCX', 'rtf'],
          ['Excel · XLSX', 'excel'],
          ['PowerPoint · PPTX', 'powerpoint'],
          ['Extensions', 'extensions'],
        ].map(([text, id]) => ({ text, link: guide.link + '#' + id })),
      },
      {
        text: en ? 'Project' : 'Dự án',
        items: [
          { text: 'GitHub', link: github },
          { text: 'npm · bm-office', link: npm },
        ],
      },
    ],
    outline: { label: en ? 'On this page' : 'Trên trang này', level: [2, 3] },
    docFooter: { prev: en ? 'Previous' : 'Trang trước', next: en ? 'Next' : 'Tiếp theo' },
    langMenuLabel: en ? 'Language' : 'Ngôn ngữ',
    sidebarMenuLabel: en ? 'Menu' : 'Danh mục',
    darkModeSwitchLabel: en ? 'Appearance' : 'Giao diện',
    returnToTopLabel: en ? 'Back to top' : 'Về đầu trang',
  }
}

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
  locales: {
    root: { label: 'Tiếng Việt', lang: 'vi-VN', themeConfig: navigation(false) },
    en: {
      label: 'English',
      lang: 'en-US',
      description: 'Edit Word, Excel and PowerPoint files in the browser with TypeScript.',
      themeConfig: navigation(true),
    },
  },
  themeConfig: {
    logo: '/bm.svg',
    socialLinks: [{ icon: 'github', link: github }],
    search: {
      provider: 'local',
      options: {
        locales: {
          root: {
            translations: {
              button: { buttonText: 'Tìm kiếm', buttonAriaLabel: 'Tìm kiếm' },
              modal: {
                noResultsText: 'Không có kết quả cho',
                resetButtonTitle: 'Xóa',
                footer: { selectText: 'chọn', navigateText: 'di chuyển', closeText: 'đóng' },
              },
            },
          },
        },
      },
    },
  },
})
