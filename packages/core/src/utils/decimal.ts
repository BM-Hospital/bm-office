/**
 * Where a decimal tab stop aligns `text`, what stands between the tab and the next one: at the last decimal symbol of
 * its first number that has one, never at a grouping character. -1: at the text's end. `symbol`: the document's decimal
 * symbol; where nothing says it, the number does (3,5 and 0,125 have one, 1,234 and 1.234.567 are grouped).
 */
export function decimalAt(text: string, symbol?: string): number {
  const marks = symbol || '.,'
  let at = -1
  let i = 0
  for (; i < text.length; i++) {
    if (marks.includes(text[i]) && /\d/.test(text[i + 1] ?? '')) at = i
    else if (at >= 0 && !/[\d.,]/.test(text[i])) break
  }
  // (one the text ends with, where nothing before it is one: `100.`)
  const last = i > 0 && i === text.length && marks.includes(text[i - 1]) ? i - 1 : -1
  if (at < 0) return last
  if (symbol) return at
  let from = at
  while (from > 0 && /[\d.,]/.test(text[from - 1])) from--
  const before = text.slice(from, at)
  // (no group begins with a 0)
  const grouped = before.includes(text[at]) || (text[at] === ',' && /^[1-9]\d{0,2}$/.test(before) && /^\d{3}(?!\d)/.test(text.slice(at + 1)))
  return grouped ? last : at
}
