import { readFileSync, readdirSync } from 'node:fs'
import { posix } from 'node:path'
import { parseSync } from 'rolldown/utils'
import { expect, it } from 'vitest'

const formats = ['word', 'excel', 'powerpoint']
const core = 'packages/core/src/'

it('keeps format workspaces independent and core shared', () => {
  const graph = new Map<string, string[]>()
  for (const name of [...formats, 'core']) {
    const root = 'packages/' + name + '/'
    const files = readdirSync(root + 'src', { recursive: true, encoding: 'utf8' })
      .filter((file) => file.endsWith('.ts'))
      .map((file) => 'src/' + file.replaceAll('\\', '/'))
    files.push(...readdirSync(root).filter((file) => file.endsWith('.ts')))
    for (const file of files) {
      const id = root + file
      const code = readFileSync(id, 'utf8')
      const { module } = parseSync(id, code)
      const imports = [
        ...module.staticImports.map((i) => i.moduleRequest.value),
        ...module.staticExports.flatMap((e) =>
          e.entries.flatMap((i) => (i.moduleRequest ? [i.moduleRequest.value] : [])),
        ),
        ...module.dynamicImports.map(({ moduleRequest: r }) => code.slice(r.start + 1, r.end - 1)),
      ]
      const edges: string[] = []
      for (const spec of new Set(imports)) {
        if (spec.startsWith('.')) {
          const target = posix.join(posix.dirname(id), spec)
          expect(target.startsWith(root), id + ' imports ' + spec).toBe(true)
          edges.push(target + '.ts')
        } else if (spec.startsWith('bm-office-core/')) {
          edges.push(core + spec.slice('bm-office-core/'.length) + '.ts')
        } else {
          expect(spec, id).not.toMatch(/^bm-office(?:-|\/|$)/)
        }
      }
      graph.set(id, edges)
    }
  }
  const reachable = formats.map((name) => {
    const seen = new Set(
      [...graph.keys()].filter((id) => id.startsWith('packages/' + name + '/') && !id.includes('/src/')),
    )
    seen.add('packages/core/index.ts')
    for (const file of seen) for (const dep of graph.get(file) ?? []) seen.add(dep)
    return seen
  })
  for (const id of graph.keys()) {
    const count = reachable.filter((files) => files.has(id)).length
    expect(count, id).toBeGreaterThanOrEqual(id.startsWith(core) ? 2 : 1)
  }
})
