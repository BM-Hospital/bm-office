import { openPackage, type Input } from './archive/open'
import type { DocKind, OpcPackage } from './archive/opc'

export interface OfficeContext {
  readonly pkg: OpcPackage
  readonly path: string
  readonly kind: DocKind
}

export interface Extension<K extends DocKind = DocKind, N extends string = string, V = unknown> {
  readonly format: K
  readonly name: N
  readonly setup: (context: OfficeContext) => V
}

export function defineExtension<K extends DocKind, N extends string, V>(extension: Extension<K, N, V>) {
  return Object.freeze({ ...extension })
}

export type Opened<E extends readonly Extension[]> = {
  [K in E[number]['format']]: { readonly kind: K } & {
    readonly [P in E[number] as K extends P['format'] ? P['name'] : never]: ReturnType<P['setup']>
  }
}[E[number]['format']]

export function createOffice<const E extends readonly Extension[]>({ extensions }: { extensions: E }) {
  const registry = new Map<DocKind, Map<string, Extension['setup']>>()
  for (const { format, name, setup } of extensions) {
    if (!name || name === 'kind' || name === 'then' || name in Object.prototype)
      throw new TypeError('Invalid extension name ' + name)
    let group = registry.get(format)
    if (!group) registry.set(format, (group = new Map()))
    if (group.has(name)) throw new TypeError('Duplicate extension ' + format + '/' + name)
    group.set(name, setup)
  }
  return {
    async open(input: Input): Promise<Opened<E>> {
      const context = Object.freeze(await openPackage(input))
      const group = registry.get(context.kind)
      if (!group) throw new TypeError('No extensions registered for ' + context.kind)
      const result: Record<string, unknown> = { kind: context.kind }
      for (const [name, setup] of group) result[name] = setup(context)
      return Object.freeze(result) as Opened<E>
    },
  }
}
