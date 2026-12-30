import { readFileSync } from 'node:fs'
import { defineLoader } from 'vitepress'
export default defineLoader({
  watch: ['../../public/skills/bm-office/SKILL.md'],
  load() {
    return readFileSync(new URL('../../public/skills/bm-office/SKILL.md', import.meta.url), 'utf8')
  },
})
