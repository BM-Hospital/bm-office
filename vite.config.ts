import { defineConfig } from 'vitest/config'
export default defineConfig({ test: { fsModuleCachePath: '.cache/vitest' }, resolve: { tsconfigPaths: true } })
