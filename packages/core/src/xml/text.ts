import { parseXmlStream, TreeBuilder, type XEl } from './parser'
import { ZIP_LIMITS } from '../utils/limits'
import type { OpcPackage } from '../archive/opc'

// Only keep one body child (Word) or slide tree (PowerPoint) at a time.
export async function paragraphText(pkg: OpcPackage, path: string, understood: ReadonlySet<string>) {
  const parts: string[] = []
  let first = true
  function visit(el: XEl, inParagraph = false) {
    if (el.n === 'p') {
      if (!first) parts.push('\n')
      first = false
      inParagraph = true
    } else if (inParagraph) {
      if (el.n === 't') parts.push(el.t)
      else if (el.n === 'tab' || el.n === 'ptab') parts.push('\t')
      else if (el.n === 'br' || el.n === 'cr') parts.push('\n')
      else if (el.n === 'softHyphen') parts.push('\u00ad')
      else if (el.n === 'noBreakHyphen') parts.push('\u2011')
    }
    for (const child of el.c) visit(child, inParagraph)
  }
  await parseXmlStream(
    await pkg.stream(path, undefined, ZIP_LIMITS.body),
    new TreeBuilder({
      understood,
      emitDepth: 2,
      onElement: visit,
      skip: new Set(['del', 'moveFrom', 'instrText', 'pPr', 'rPr', 'extLst']),
    }),
  )
  return parts.join('')
}
