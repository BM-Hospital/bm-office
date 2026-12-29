import { build as buildVite } from 'vite'
import { rm, readFile, writeFile } from 'node:fs/promises'
import { build } from 'rolldown'
import { dts } from 'rolldown-plugin-dts'

import pkg from '../package.json' with { type: 'json' }

const entries = Object.fromEntries(
  Object.values(pkg.exports).map((entry) => [
    entry.types.slice('./dist/'.length, -5),
    entry.import.slice('./dist/'.length, -3) + '.ts',
  ]),
)
await rm('dist', { force: true, recursive: true })
// Keep source module boundaries so consumers can discard whole dependency trees.
await build({
  input: Object.values(entries).filter((file) => file !== entries['editor/index']),
  output: { dir: 'dist', format: 'es', preserveModules: true, preserveModulesRoot: process.cwd(), minify: true },
})
// Emit shared declarations once to preserve type identity across extensions.
await build({
  input: entries,
  external: [/^react(?:-dom)?(?:\/|$)/, 'pdfjs-dist'],
  plugins: [dts({ generator: 'tsgo', dtsOnly: true })],
  output: { dir: 'dist', format: 'es' },
})

// Compile JSX, injected CSS and the inline browser worker only for the editor.
await buildVite({
  configFile: false,
  worker: { format: 'es' },
  build: {
    target: 'es2022',
    emptyOutDir: false,
    outDir: 'dist/packages/editor',
    lib: { entry: entries['editor/index'], formats: ['es'], fileName: () => 'index.js' },
    rolldownOptions: { external: [/^react(?:-dom)?(?:\/|$)/] },
  },
})

const presets = await readFile('packages/core/src/drawingml/presets.ts', 'utf8')
const notice = presets.match(/\/\*\s*(COPYRIGHT NOTICE[\s\S]*?)\*\//)?.[1]
if (!notice) throw new Error('Missing Ecma notice')
await writeFile('dist/NOTICE.txt', notice.trim() + '\n')
