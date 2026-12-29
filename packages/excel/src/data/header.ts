/** Whether the first row of a list is its header, going by what its columns hold (a CSV, and many a sheet, says it nowhere). */

/** texts that stand for a value that is not known: they say nothing of their column */
const UNKNOWN = /^(?:[-–—.?/\s]*|n\/?a|null|none|nil)$/i
/** a date, a time, an amount, a phone number, a code of digits: digits, and what stands between and around them */
const DIGITS = /^[+\-(#'\p{Sc}\s]*\d[\d\s.,:/()+-]*[%\p{Sc}]?$/u
/** a date with the name of its month: 2 May 2026, 02-May-26, May 2, 2026 */
const NAMED_DATE = /^(?:\d{1,2}\.?[\s\-/]+\p{L}{3,}\.?[\s\-/,]+\d{2,4}|\p{L}{3,}\.?\s+\d{1,2},?\s+\d{4})$/u
const EMAIL = /^[^\s@]+@[^\s@]+\.[^\s@]+$/

export type TextKind = 'digits' | 'date' | 'mail'

/** what a text is when it is not just words */
export function textKind(text: string): TextKind | undefined {
  const t = text.trim()
  // (longer than any of these: not looked through)
  if (!t || t.length > 80) return undefined
  return DIGITS.test(t) ? 'digits' : NAMED_DATE.test(t) ? 'date' : EMAIL.test(t) ? 'mail' : undefined
}

/** A column under `head`, looked at from the top, a text at a time: does the first row name it? */
export class ColumnLook {
  private kind: TextKind | undefined
  private n = 0

  /** false: `head` is no name of a column, whatever is under it */
  static names(head: string): boolean {
    return !UNKNOWN.test(head.trim()) && !textKind(head) && /\p{L}/u.test(head)
  }

  /** the next text of the column ('' for an empty cell); false once it can be told that this is no column with a name */
  add(text: string): boolean {
    if (text === '' || text === '-' || UNKNOWN.test(text.trim())) return true
    const k = textKind(text)
    if (!k || (this.kind && k !== this.kind)) return false
    this.kind = k
    this.n++
    return true
  }

  /** the texts that said something were two at least */
  get named(): boolean {
    return this.n > 1
  }
}

/**
 * Whether `head` names a column whose cells below are `texts` (from the top; '' for an empty one): it is words, and they
 * are, all that say something and two at least, of one kind.
 */
export function namesColumn(head: string, texts: Iterable<string>): boolean {
  if (!ColumnLook.names(head)) return false
  const look = new ColumnLook()
  for (const text of texts) if (!look.add(text)) return false
  return look.named
}
