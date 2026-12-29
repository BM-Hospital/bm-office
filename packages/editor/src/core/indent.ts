/** Indentation of source text, as the source editor's keys change it. DOM-free. */

/** lines looked at to tell a file's indentation */
const LOOK = 5000

/**
 * What a file indents by: a tab when more of its indented lines start with one, else the step most of its lines go in
 * by (2 to 8 spaces). Two spaces when nothing in it says.
 */
export function indentUnit(text: string): string {
  let tabs = 0
  let spaces = 0
  // the lines this one is inside of, by their indentation
  const open = [0]
  const steps = new Map<number, number>()
  for (let at = 0, n = 0; at < text.length && n < LOOK; n++) {
    const nl = text.indexOf('\n', at)
    const end = nl < 0 ? text.length : nl
    let i = at
    while (i < end && text[i] === ' ') i++
    // (an empty line says nothing; one led by a tab is not counted in spaces)
    if (i < end && text[i] !== '\r') {
      if (text[at] === '\t') tabs++
      else if (text[i] !== '\t') {
        const w = i - at
        // (one space more is an alignment, as in the lines of a block comment, not a level)
        if (w > 1) spaces++
        // each line says how far in it is from the one it is inside of: of the lines of a block and one aligned with
        // something on the line before it, the block has more
        while (open.length > 1 && open[open.length - 1] >= w) open.pop()
        const step = w - open[open.length - 1]
        if (step >= 2 && step <= 8) steps.set(step, (steps.get(step) ?? 0) + 1)
        if (step >= 2) open.push(w)
      }
    }
    at = end + 1
  }
  if (tabs > spaces) return '\t'
  let best = 2
  let count = 0
  for (const [w, c] of steps) if (c > count || (c === count && w < best)) [best, count] = [w, c]
  return ' '.repeat(best)
}

export interface TextEdit {
  /** the text [from, to) is replaced by `text` */
  from: number
  to: number
  text: string
  /** the selection afterwards */
  start: number
  end: number
}

/** the selection takes in more than one line, or all of one */
export function wholeLines(text: string, a: number, b: number): boolean {
  if (a === b) return false
  if (text.slice(a, b).includes('\n')) return true
  const end = text.indexOf('\n', b)
  return (a === 0 || text[a - 1] === '\n') && b === (end < 0 ? text.length : end)
}

/**
 * The lines the selection [a, b) is on, one level further in or (`out`) out; null when that changes nothing. A selection
 * that ends at the start of a line leaves that line out; an empty line gets no indentation.
 */
export function shiftLines(text: string, a: number, b: number, unit: string, out: boolean): TextEdit | null {
  const from = text.lastIndexOf('\n', a - 1) + 1
  const last = b > a && text[b - 1] === '\n' ? b - 1 : b
  const nl = text.indexOf('\n', last)
  const to = nl < 0 ? text.length : nl
  // a level is a tab, or as many spaces as one is wide (a line may be indented the other way than the file)
  const width = unit === '\t' ? 4 : unit.length
  let start = a
  let end = b
  let at = from
  const lines = text.slice(from, to).split('\n').map((line) => {
    let cut = 0
    let add = ''
    if (!out) add = line.trim() ? unit : ''
    else if (line[0] === '\t') cut = 1
    else while (cut < width && line[cut] === ' ') cut++
    // (a selection from the start of a line stays from its start; a place in the indentation taken away goes to where it was)
    if (at < a || (at === a && a === b)) start += add.length - Math.min(cut, a - at)
    if (at < b || (at === b && a === b)) end += add.length - Math.min(cut, b - at)
    at += line.length + 1
    return add + line.slice(cut)
  })
  const next = lines.join('\n')
  return next === text.slice(from, to) ? null : { from, to, text: next, start, end }
}

/** languages whose lines ending in a colon open a block */
const COLON = new Set(['python', 'yaml'])
/** languages without blocks in brackets: a line of text may end in one */
const PROSE = new Set(['markdown', 'text', 'html', 'xml', 'diff', 'mermaid', 'plantuml'])

/** the indentation of a new line after `line` (the text before the caret on its line): the line's own, a level more where it opens a block */
export function nextIndent(line: string, unit: string, language: string | undefined): string {
  const own = /^[ \t]*/.exec(line)![0]
  if (!language || PROSE.has(language)) return own
  const end = line.trimEnd().at(-1) ?? ''
  return '{[('.includes(end || ' ') || (end === ':' && COLON.has(language)) ? own + unit : own
}
