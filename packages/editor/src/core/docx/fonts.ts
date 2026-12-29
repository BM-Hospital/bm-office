import { scriptParts } from '../../../../word/src/text/scripts'
import type { Block, DocxMeta, RunStyle } from '../../../../word/src/types'
export function docxFonts(blocks: Iterable<Block>, into = new Set<string>()): Set<string> {
  const add = (text: string, s: RunStyle) => {
    if (s.font) into.add(s.font)
    for (const part of scriptParts(text, s) ?? []) if (part.s.font) into.add(part.s.font)
  }
  const walk = (b: Block) => {
    if (b.t === 'p') {
      if (b.markFont) into.add(b.markFont)
      if (b.marker) add(b.marker.text, b.marker.s)
      for (const x of b.runs) {
        if (x.t === 'box') x.blocks.forEach(walk)
        else if (x.t === 'text' || x.t === 'field' || x.t === 'ref') add('text' in x ? x.text : '1', x.s)
      }
    } else if (b.t === 'tbl') for (const r of b.rows) for (const c of r.cells) c.blocks.forEach(walk)
  }
  for (const b of blocks) walk(b)
  return into
}

/** …and of what every page shows: the body's default font, headers and footers */
export function docxPageFonts(meta: DocxMeta, into = new Set<string>()): Set<string> {
  if (meta.font) into.add(meta.font)
  for (const part of [meta.header, meta.footer, meta.firstHeader, meta.firstFooter, meta.evenHeader, meta.evenFooter, ...(meta.parts?.values() ?? [])]) if (part) docxFonts(part, into)
  return into
}
