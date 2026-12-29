import assert from 'node:assert/strict'
import { createHash } from 'node:crypto'
import { mkdtemp, rmdir, unlink } from 'node:fs/promises'
import { cpus, tmpdir } from 'node:os'
import { resolve } from 'node:path'
import { pathToFileURL } from 'node:url'
import { rolldown } from 'rolldown'

const here = import.meta.dirname
const upstream = resolve(process.env.OFFICE_ENGINE ?? resolve(here, '../../p10node/office-engine'))
const fork = resolve(here, '..')
const warmups = 10
const rounds = Number(process.env.BENCH_ROUNDS ?? 40)
assert(Number.isInteger(rounds) && rounds >= 2 && rounds % 2 === 0, 'BENCH_ROUNDS must be positive and even')

async function bundle(root, entry) {
  const build = await rolldown({
    input: resolve(here, entry),
    platform: 'node',
    resolve: {
      alias:
        root === fork
          ? {
              '@core/source': resolve(root, 'packages/core/src/archive/source.ts'),
              '@core/zip': resolve(root, 'packages/core/src/archive/zip.ts'),
              '@core/opc': resolve(root, 'packages/core/src/archive/opc.ts'),
              '@core/docx/parser': resolve(root, 'packages/word/src/parser.ts'),
              '@core/xlsx/workbook': resolve(root, 'packages/excel/src/workbook.ts'),
              '@core/pptx/parser': resolve(root, 'packages/powerpoint/src/parser.ts'),
            }
          : { '@core': resolve(root, 'src/core') },
    },
  })
  const dir = await mkdtemp(resolve(tmpdir(), 'bm-office-'))
  const file = resolve(dir, 'entry.mjs')
  try {
    await build.write({ file, format: 'esm', codeSplitting: false })
    return await import(pathToFileURL(file).href)
  } finally {
    await build.close()
    await unlink(file).catch((e) => {
      if (e.code !== 'ENOENT') throw e
    })
    await rmdir(dir)
  }
}

const scaling = process.argv.includes('--scale')
const { fixtures } = await bundle(upstream, 'fixtures.mjs')
const samples = scaling ? await scaleFixtures() : await fixtures()
async function scaleFixtures() {
  const { docx, xlsx } = await fixtures()
  return Object.fromEntries(
    [500, 1000, 2000].flatMap((n) => [
      ['marks-' + n, docx],
      ['sheets-' + n, xlsx],
    ]),
  )
}
const engines = [await bundle(upstream, 'read.mjs'), await bundle(fork, 'read.mjs')]

function median(times) {
  const sorted = times.toSorted((a, b) => a - b)
  return (sorted[rounds / 2 - 1] + sorted[rounds / 2]) / 2
}

console.log(`${process.version} ${process.platform}/${process.arch} ${cpus()[0]?.model}`)
console.log(`Baseline: ${upstream} | ${warmups} warmups + ${rounds} alternating pairs`)
const results = []
for (const [format, bytes] of Object.entries(samples)) {
  const run = scaling
    ? await Promise.all(engines.map((engine) => engine.prepare(bytes, format)))
    : engines.map((engine) => () => engine.read(bytes))
  const times = [[], []]
  for (let i = -warmups; i < rounds; i++) {
    let reference
    for (const id of i % 2 ? [1, 0] : [0, 1]) {
      const start = performance.now()
      const output = await run[id]()
      const elapsed = performance.now() - start
      if (i >= 0) times[id].push(elapsed)
      assert.equal(output.length, scaling ? Number(format.split('-')[1]) : { docx: 1000, xlsx: 2000, pptx: 40 }[format])
      if (i === -warmups) {
        if (format === 'xlsx') assert(output.every((row) => row.cells.length === 8))
        if (format === 'pptx') assert(output.every((slide) => slide.els.length === 8))
        if (id === 0) reference = output
        else assert.deepStrictEqual(output, reference)
      }
    }
  }
  const [before, after] = times.map(median)
  console.log(`${format} ${bytes.length} bytes SHA256 ${createHash('sha256').update(bytes).digest('hex')}`)
  if (process.env.BENCH_RAW) console.log(JSON.stringify({ format, times }))
  results.push({
    format,
    'office-engine ms': before.toFixed(2),
    'bm-office ms': after.toFixed(2),
    speedup: (before / after).toFixed(3) + '×',
    'time saved': ((1 - after / before) * 100).toFixed(2) + '%',
  })
}
console.table(results)
