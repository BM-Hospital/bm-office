import { readFile } from 'node:fs/promises'
import assert from 'node:assert/strict'
import { gzipSync } from 'node:zlib'
import { build } from 'vite'

// Resolve package.json exports from the built package, bypassing source aliases.
const sizes = []
for (const [name, symbol, plugins] of [
  ['word/text', 'text', ['WordText']],
  ['word/comments', 'comments', ['WordComments']],
  ['word/text', 'text', ['WordText', 'WordComments']],
  ['excel/rows', 'rows', ['ExcelRows']],
  ['powerpoint/text', 'slideText', ['SlideText']],
  ['excel', 'colName'],
  ['word', 'textToParas'],
  ['excel', 'formatGeneral'],
  ['word', 'open'],
  ['word/comments', 'open'],
  ['word/comments', '*'],
  ['excel', 'open'],
  ['powerpoint', 'open'],
  ['word', '*'],
  ['excel', '*'],
  ['powerpoint', '*'],
]) {
  const id = import.meta.dirname.replaceAll('\\', '/') + '/consumer.js'
  const specifier = 'bm-office/' + name
  const result = await build({
    configFile: false,
    logLevel: 'error',
    plugins: [
      {
        name: 'consumer',
        enforce: 'pre',
        resolveId(source) {
          if (source.replaceAll('\\', '/') === id) return id
        },
        load(path) {
          if (path === id && plugins)
            return [
              'import {createOffice} from "bm-office"',
              ...plugins.map(
                (p) => 'import {' + p + '} from "bm-office/' + (p === 'WordComments' ? 'word/comments' : name) + '"',
              ),
              'export const open=createOffice({extensions:[' + plugins.join(',') + ']}).open',
            ].join('\n')
          if (path.replaceAll('\\', '/').endsWith('/bench/consumer.js'))
            return 'export ' + (symbol === '*' ? '*' : '{' + symbol + '}') + ' from "' + specifier + '"'
        },
      },
    ],
    build: {
      write: false,
      minify: 'oxc',
      target: 'esnext',
      lib: { entry: id, formats: ['es'] },
      rolldownOptions: { output: { minify: true } },
    },
  })
  const chunks = [result]
    .flat()
    .flatMap((r) => r.output)
    .filter((c) => c.type === 'chunk')
  if (name.startsWith('word')) {
    const modules = chunks.flatMap((c) => Object.keys(c.modules)).map((id) => id.replaceAll('\\', '/'))
    for (const file of ['word/src/comments.js', 'core/src/ooxml/comments.js']) {
      assert.equal(
        modules.some((id) => id.endsWith('/' + file)),
        plugins ? plugins.includes('WordComments') : name === 'word/comments',
        name + ' ' + symbol + ' ' + file,
      )
    }
  }
  const code = chunks.map((c) => c.code).join('')
  assert(chunks.some((c) => c.exports.includes(plugins || symbol === '*' ? 'open' : symbol)))
  assert.equal(chunks.length, 1)
  assert.deepEqual(chunks[0].imports, [])
  const api = await import('data:text/javascript;base64,' + Buffer.from(code).toString('base64'))
  if (symbol === 'colName') assert.equal(api.colName(26), 'AA')
  if (symbol === 'textToParas') assert.equal(api.textToParas('A\nB').length, 2)
  if (symbol === 'formatGeneral') assert.equal(api.formatGeneral(42), '42')
  if (symbol === 'open' || symbol === '*') {
    const { newFile } = await import(specifier)
    const doc = await api.open(await newFile())
    assert(doc.mainPath.endsWith('.xml'))
    if (name.startsWith('word')) assert.equal(!!doc.comments, name === 'word/comments')
  }
  if (plugins) {
    const file = { word: 'ban-tin.docx', excel: 'chi-phi.xlsx', powerpoint: 'ke-hoach.pptx' }[name.split('/')[0]]
    const doc = await api.open(await readFile(new URL('../docs/public/demo/' + file, import.meta.url)))
    assert.equal(typeof doc[symbol], 'function')
    if (name.startsWith('word')) assert.equal(typeof doc.comments === 'function', plugins.includes('WordComments'))
    const value = await doc[symbol]()
    if (symbol === 'rows') assert.equal(value[2].cells[1].value, 24)
    else if (symbol === 'comments') assert.deepEqual(value, [])
    else assert(value.length > 10)
    assert(Buffer.byteLength(code) < (plugins.includes('WordComments') ? 85000 : 70000))
    for (const id of Object.keys(chunks[0].modules)) {
      assert(!/\/(formula|layout|edit|drawingml)\/|\/(workbook|calc|editor)\.js$/.test(id.replaceAll('\\', '/')), id)
    }
  }
  sizes.push({
    name,
    symbol: plugins?.join('+') ?? symbol,
    bytes: Buffer.byteLength(code),
    gzip: gzipSync(code).length,
  })
}
console.table(sizes)

// Catch accidental eager loading of the workbook, parser or editor in utility imports.
for (const { symbol, bytes } of sizes) {
  if (symbol === 'colName') assert(bytes < 1024)
  if (symbol === 'textToParas' || symbol === 'formatGeneral') assert(bytes < 8192)
}
