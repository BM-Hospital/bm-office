import type { OpcPackage, Rels } from './opc'
import { isNode, type RNode } from '../xml/raw'

/**
 * The prefixes of the relationships' namespace in `xml`: those it declares, and `r` (a part written anew may leave it
 * to be declared when it is saved)
 */
export const relPrefixes = (xml: string) =>
  new Set(['r', ...[...xml.matchAll(/xmlns:([\w.-]+)\s*=\s*["']http:\/\/(?:schemas\.openxmlformats\.org\/officeDocument\/2006|purl\.oclc\.org\/ooxml\/officeDocument)\/relationships["']/g)].map((m) => m[1])])

/** the relationship ids the part `xml` names: the attributes of the relationships' namespace (`r:id`, `r:embed`…), and VML's `o:relid` */
export function namedIn(xml: string): Set<string> {
  const prefixes = [...relPrefixes(xml)].map((p) => p.replace(/\./g, '\\.')).join('|')
  return new Set([...xml.matchAll(new RegExp(`\\s(?:(?:${prefixes}):[\\w.-]+|o:relid)\\s*=\\s*(?:"([^"]*)"|'([^']*)')`, 'g'))].map((m) => m[1] ?? m[2]))
}

/** the relationship ids `n` and what is below it name (attributes in the relationships' namespace) */
export function relIdsIn(n: RNode, prefixes: Set<string>, out = new Set<string>()): Set<string> {
  for (const m of n.a.matchAll(/([\w.-]+):([\w.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) if (prefixes.has(m[1])) out.add(m[3] ?? m[4] ?? '')
  for (const c of n.c) if (isNode(c)) relIdsIn(c, prefixes, out)
  return out
}

/**
 * The diagram drawings that go with the relationships `out` of a part (`rels`: all of them). A diagram's drawing is
 * named by its data, not by the part that shows it: it goes with the data that named it, unless data that stays names
 * it too.
 */
export async function drawingsOf(pkg: OpcPackage, rels: Rels, out: Set<string>): Promise<string[]> {
  const named = async (going: boolean) => {
    const ids = new Set<string>()
    for (const r of rels.values()) {
      if (r.external || !r.type.endsWith('/diagramData') || out.has(r.id) !== going || !pkg.has(r.target)) continue
      for (const m of (await pkg.text(r.target)).matchAll(/\brelId\s*=\s*["']([^"']+)["']/g)) if (rels.get(m[1])?.type.endsWith('/diagramDrawing')) ids.add(m[1])
    }
    return ids
  }
  const kept = await named(false)
  return [...(await named(true))].filter((id) => !kept.has(id))
}

/**
 * Removes the package's thumbnail: a picture of the document as it was, which may show what has since been deleted.
 * (Nothing here draws a new one.)
 */
export async function dropThumbnail(pkg: OpcPackage): Promise<void> {
  const ids = [...(await pkg.rels('')).values()].filter((r) => r.type.endsWith('/metadata/thumbnail')).map((r) => r.id)
  if (ids.length) await pkg.dropOrphaned(() => pkg.removeRels('', ids))
}

