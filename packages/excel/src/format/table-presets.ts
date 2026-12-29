/**
 * The sixty built-in table styles (`TableStyleLight1`…`21`, `Medium1`…`28`, `Dark1`…`11`), which a file names and does
 * not describe. Written as rules: each family of styles repeats one layout over the accent colors of the theme, so a
 * style is its layout, its color and a few tints. Colors are the theme's, by the number a sheet gives them.
 */

/** the elements of a table style, in the order they are laid over each other (ECMA-376 18.8.83, 18.18.93) */
export const TABLE_ELEMENTS = [
  'wholeTable',
  'firstColumnStripe',
  'secondColumnStripe',
  'firstRowStripe',
  'secondRowStripe',
  'lastColumn',
  'firstColumn',
  'headerRow',
  'totalRow',
  'firstHeaderCell',
  'lastHeaderCell',
  'firstTotalCell',
  'lastTotalCell',
] as const

export type TableElement = (typeof TABLE_ELEMENTS)[number]
/** the outer lines of an element, and those between its cells */
export type TableEdge = 'left' | 'right' | 'top' | 'bottom' | 'vertical' | 'horizontal'
export type LineStyle = 'thin' | 'medium' | 'thick' | 'double'
/** a theme color (0 the background's, 1 the text's, 4 to 9 the accents) and how much lighter (+) or darker (-) */
export type Tone = [theme: number, tint?: number]

export interface PresetPart {
  b?: true
  color?: Tone
  fill?: Tone
  lines?: Partial<Record<TableEdge, [LineStyle, Tone]>>
}

export type Preset = Partial<Record<TableElement, PresetPart>>

const WHITE: Tone = [0]
const TEXT: Tone = [1]

const around = (style: LineStyle, tone: Tone, edges: TableEdge[]): PresetPart['lines'] => Object.fromEntries(edges.map((e) => [e, [style, tone]]))
const BOX: TableEdge[] = ['left', 'right', 'top', 'bottom']
const GRID: TableEdge[] = [...BOX, 'vertical', 'horizontal']

/** the header and total rows, the first and last columns and the stripes most styles have */
function parts(whole: PresetPart, header: PresetPart, total: PresetPart, column: PresetPart, stripe: PresetPart): Preset {
  return { wholeTable: whole, headerRow: header, totalRow: total, firstColumn: column, lastColumn: column, firstRowStripe: stripe, firstColumnStripe: stripe }
}

function light(group: number, c: Tone, gray: boolean): Preset {
  const stripe: PresetPart = { fill: gray ? [0, -0.15] : [c[0], 0.8] }
  if (group === 0) {
    const ink: Tone = gray ? TEXT : [c[0], -0.25]
    return parts(
      { color: ink, lines: around('thin', c, ['top', 'bottom']) },
      { b: true, color: ink, lines: around('thin', c, ['bottom']) },
      { b: true, color: ink, lines: around('thin', c, ['top']) },
      { b: true, color: ink },
      stripe,
    )
  }
  const total: PresetPart = { b: true, color: TEXT, lines: around('double', c, ['top']) }
  const column: PresetPart = { b: true, color: TEXT }
  if (group === 2) return parts({ color: TEXT, lines: around('thin', c, GRID) }, { b: true, color: TEXT, lines: around('medium', c, ['bottom']) }, total, column, stripe)
  // (the stripes of these are lines, not fills: one above each row, one left of each column)
  const row: PresetPart = { lines: around('thin', c, ['top']) }
  const col: PresetPart = { lines: around('thin', c, ['left']) }
  return { ...parts({ color: TEXT, lines: around('thin', c, BOX) }, { b: true, color: WHITE, fill: c }, total, column, row), secondRowStripe: row, firstColumnStripe: col, secondColumnStripe: col }
}

function medium(group: number, c: Tone, gray: boolean): Preset {
  /** the fill of the table and of its stripes, where it is filled all over */
  const pale: [Tone, Tone] = gray ? [[0, -0.15], [0, -0.35]] : [[c[0], 0.8], [c[0], 0.6]]
  const soft: Tone = gray ? TEXT : [c[0], 0.4]
  const stripe: PresetPart = { fill: pale[0] }
  if (group === 0)
    return parts(
      { color: TEXT, lines: around('thin', soft, [...BOX, 'horizontal']) },
      { b: true, color: WHITE, fill: c },
      { b: true, color: TEXT, lines: around('double', c, ['top']) },
      { b: true, color: TEXT },
      stripe,
    )
  if (group === 1)
    return parts(
      { color: TEXT, fill: pale[0], lines: around('thin', WHITE, ['vertical', 'horizontal']) },
      { b: true, color: WHITE, fill: c, lines: around('thick', WHITE, ['bottom']) },
      { b: true, color: WHITE, fill: c, lines: around('thick', WHITE, ['top']) },
      { b: true, color: WHITE, fill: c },
      { fill: pale[1] },
    )
  if (group === 2) {
    // (the gray one of these has every line, the others only one above and one below the table)
    const lines = { ...(gray ? around('thin', TEXT, GRID) : {}), ...around('medium', TEXT, ['top', 'bottom']) }
    return parts(
      { color: TEXT, lines },
      { b: true, color: WHITE, fill: c, lines: around('medium', TEXT, ['bottom']) },
      { lines: around('double', TEXT, ['top']) },
      { b: true, color: WHITE, fill: c },
      { fill: [0, -0.15] },
    )
  }
  return parts(
    { color: TEXT, fill: pale[0], lines: around('thin', soft, GRID) },
    { b: true, color: TEXT },
    { b: true, color: TEXT, lines: around('medium', c, ['top']) },
    { b: true, color: TEXT },
    { fill: pale[1] },
  )
}

/** `Dark1`…`Dark7`: filled with the color itself, the header black */
function dark(c: Tone, gray: boolean): Preset {
  const shade: Tone = gray ? [1, 0.25] : [c[0], -0.25]
  const edge = (side: TableEdge): PresetPart => ({ b: true, color: WHITE, fill: shade, lines: around('medium', WHITE, [side]) })
  return {
    wholeTable: { color: WHITE, fill: gray ? [1, 0.45] : c },
    headerRow: { b: true, color: WHITE, fill: TEXT, lines: around('medium', WHITE, ['bottom']) },
    totalRow: { b: true, color: WHITE, fill: gray ? [1, 0.15] : [c[0], -0.5], lines: around('medium', WHITE, ['top']) },
    firstColumn: edge('right'),
    lastColumn: edge('left'),
    firstRowStripe: { fill: shade },
    firstColumnStripe: { fill: shade },
  }
}

/** `Dark8`…`Dark11`: a pale table in one color, its header in the next one */
function paired(at: number): Preset {
  const c = at ? 2 + 2 * at : 0
  return parts(
    { fill: at ? [c, 0.8] : [0, -0.15] },
    { color: WHITE, fill: at ? [c + 1] : TEXT },
    { b: true, color: TEXT, lines: around('double', TEXT, ['top']) },
    { b: true, color: TEXT },
    { fill: at ? [c, 0.6] : [0, -0.35] },
  )
}

const FAMILIES: Record<string, number> = { Light: 21, Medium: 28, Dark: 11 }

/** the built-in style of that name; undefined for a name that is none of the sixty */
export function presetStyle(name: string): Preset | undefined {
  const m = /^TableStyle(Light|Medium|Dark)([1-9]\d?)$/.exec(name)
  const n = m ? Number(m[2]) : 0
  if (!m || n > FAMILIES[m[1]]) return undefined
  if (m[1] === 'Dark' && n > 7) return paired(n - 8)
  // (seven to a group: the gray one, then the six accents)
  const group = Math.floor((n - 1) / 7)
  const k = (n - 1) % 7
  const c: Tone = k ? [3 + k] : TEXT
  return m[1] === 'Light' ? light(group, c, !k) : m[1] === 'Medium' ? medium(group, c, !k) : dark(c, !k)
}
