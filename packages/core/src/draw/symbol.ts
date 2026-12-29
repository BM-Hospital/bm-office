/** Characters of the symbol fonts (Symbol, Wingdings, Webdings) set in font files: the glyph of the font itself, else one of another file */
import type { FontBook } from '../font/book'
import { isSymbolFont, symbolCodes, symbolShown } from '../graphics/symbol'

export interface Look {
  bold?: boolean
  italic?: boolean
}

const measured = (book: FontBook, text: string, font: string, { bold, italic }: Look) => book.measure({ text, font, size: 1, weight: bold ? 700 : 400, italic: !!italic })

/** true when a declared font file serves every character of `text` in the font list `font` */
export async function served(book: FontBook, text: string, font: string, look: Look): Promise<boolean> {
  const m = await measured(book, text, font, look)
  return m.pieces.every((p) => p.font || !/\S/.test(text.slice(p.from, p.to)))
}

/** the font list a declared file serves `text` in: its own, with `texts`, or with one declared family; none: undefined */
export async function servingFont(book: FontBook, text: string, own: string, texts: string[], look: Look): Promise<string | undefined> {
  if (await served(book, text, own, look)) return own
  // (a code of the private use area means what its own font says, and something else in any other)
  if (/[\uE000-\uF8FF]/.test(text)) return undefined
  let font = [own, ...texts].join(', ')
  if (await served(book, text, font, look)) return font
  // (one family at a time: a file is fetched only when it is asked)
  for (const family of book.declared()) {
    font = `${own}, "${family.replace(/"/g, '')}"`
    if (await served(book, text, font, look)) return font
  }
  return undefined
}

/** the symbol font a font list begins with */
export const symbolFontOf = (font: string | undefined): string | undefined => {
  const first = font && /^\s*(?:"([^"]*)"|'([^']*)'|([^,]*))/.exec(font)
  const name = first ? (first[1] ?? first[2] ?? first[3]).trim() : undefined
  return isSymbolFont(name) ? name : undefined
}

/**
 * `text` of the symbol font `sym`, its characters written as the font's codes or as what they show as: those its own
 * file has a glyph for as the font's codes, as Office's PDF has them, the others as what they show as. One UTF-16 unit
 * stays one.
 */
export async function symbolText(book: FontBook, text: string, sym: string, look: Look): Promise<string> {
  const codes = symbolCodes(text, sym)
  if (!/[\uF021-\uF0FF]/.test(codes) || !book.declared().includes(sym.toLowerCase())) return symbolShown(text, sym)
  const m = await measured(book, codes, `"${sym}"`, look)
  // (a space is one, for the lines to break at)
  return m.pieces.map((p) => (p.font ? codes.slice(p.from, p.to).replace(/\uF020/g, ' ') : symbolShown(text.slice(p.from, p.to), sym))).join('')
}
