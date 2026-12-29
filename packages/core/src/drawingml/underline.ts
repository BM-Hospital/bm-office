/** How the kinds of underline (`u`) are drawn: the nearest CSS has, for the screen and the PDF alike. */
export interface Underline {
  style: 'solid' | 'double' | 'dotted' | 'dashed' | 'wavy'
  heavy?: boolean
}

// (a double wavy line is not in CSS: a heavy wavy one. `words`, under the words only, is a single line)
export function underlineOf(u: string): Underline {
  const style = u === 'dbl' ? 'double' : u.startsWith('wavy') ? 'wavy' : u.startsWith('dotted') ? 'dotted' : /^(dash|dot)/.test(u) ? 'dashed' : 'solid'
  return u === 'heavy' || u.endsWith('Heavy') || u === 'wavyDbl' ? { style, heavy: true } : { style }
}
