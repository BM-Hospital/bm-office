/**
 * A table takes in what is typed beside it (Excel's AutoExpansion), and a formula typed into an empty column fills it
 * (a calculated column). Here: what an edit about to be made asks of the tables (`tableGrowth`, decided once, where the
 * user typed) and what the growth says in a table's part. `XlsxEditor` applies it, the same in every copy of a room.
 */
import { el, escText, getAttr, isNode, kidOf, kidsOf, local, parseRaw, prefixOf, rootEl, serialize, setAttr, textContent, type RNode } from 'bm-office-core/xml/raw'
import { parseFormula, parseStructured, type Ast, type TableInfo } from '../formula/index'
import type { Range, SheetOp } from '../types'
import { colName, encodeColumn, MAX_COL, MAX_ROWS } from '../workbook'

/** a cell an edit is about to write. `filled`: it gets a value or a formula. `formula`: the one typed (without `=`) */
export interface Written {
  r: number
  c: number
  filled: boolean
  formula?: string
}

/** whether a formula reads all of the data of column `c` of `t` (rows `first` to `end`): a total of it, no row of it */
function totals(formula: string, t: TableInfo, c: number, first: number, end: number): boolean {
  let ast: Ast
  try {
    ast = parseFormula(formula)
  } catch {
    return false
  }
  const column = t.columns[c - t.c0]?.toLowerCase()
  const reads = (x: unknown): boolean => {
    if (!x || typeof x !== 'object') return false
    const n = x as Ast
    if (n.type === 'ref') {
      const a = n.ref
      const rows = a.kind === 'cols' || (a.r0 <= first && a.r1 >= end)
      // (its own sheet named is its own sheet)
      const own = a.sheet === undefined || a.sheet.toLowerCase() === t.sheet.toLowerCase()
      return own && a.kind !== 'cell' && rows && (a.kind === 'rows' || (a.c0 <= c && a.c1 >= c))
    }
    if (n.type === 'name') {
      const s = parseStructured(n.name)
      if (!s || s.thisRow || (s.table ?? t.name).toLowerCase() !== t.name.toLowerCase()) return false
      // (no column named: all of them)
      return !!column && (s.col0 === undefined || [s.col0, s.col1].some((name) => name?.toLowerCase() === column))
    }
    return Object.values(x).some(reads)
  }
  return reads(ast)
}

/**
 * The operation the tables of a sheet ask for after `written`, told from the sheet as it is before them (`filled`:
 * whether a cell holds a value or a formula there). `inWay`: the cells something else than table `t` has (`obstacles`).
 * Undefined: no table grows and no column is filled.
 */
export function tableGrowth(tables: TableInfo[], written: Written[], filled: (r: number, c: number) => boolean, inWay: (t: TableInfo) => Range[]): SheetOp | undefined {
  const typed = written.filter((w) => w.filled)
  if (!typed.length) return
  let r0 = Infinity
  let c0 = Infinity
  for (const w of written) {
    r0 = Math.min(r0, w.r)
    c0 = Math.min(c0, w.c)
  }
  const rows = new Map<number, Written[]>()
  for (const w of typed) {
    const row = rows.get(w.r)
    if (row) row.push(w)
    else rows.set(w.r, [w])
  }
  const empty = (a: Range) => {
    for (let r = a.r0; r <= a.r1; r++) for (let c = a.c0; c <= a.c1; c++) if (filled(r, c)) return false
    return true
  }
  for (const t of tables) {
    // (a table bound to a query or to XML takes its rows and columns from there)
    // (a block that starts above or left of the table is not typed beside it)
    if (t.bound || r0 < t.r0 || c0 < t.c0 || r0 > t.r1 + 1 || c0 > t.c1 + 1) continue
    const first = t.r0 + t.headers
    // (asked once, however many rows a paste has)
    const others = inWay(t)
    let rowEnd = t.totals ? t.r1 : MAX_ROWS - 1
    for (const g of others) if (g.c0 <= t.c1 && g.c1 >= t.c0 && g.r1 > t.r1) rowEnd = Math.min(rowEnd, Math.max(g.r0, t.r1 + 1) - 1)
    let r1 = t.r1
    while (r1 < rowEnd) {
      const cells = rows.get(r1 + 1)?.filter((w) => w.c >= t.c0 && w.c <= t.c1)
      if (!cells?.length || !empty({ r0: r1 + 1, r1: r1 + 1, c0: t.c0, c1: t.c1 })) break
      // (a sum of a column typed under it is its total, not one more of what it adds up)
      if (cells.some((w) => w.formula !== undefined && totals(w.formula, t, w.c, first, t.r1))) break
      r1++
    }
    let colEnd = MAX_COL - 1
    for (const g of others) if (g.r0 <= r1 && g.r1 >= t.r0 && g.c1 > t.c1) colEnd = Math.min(colEnd, Math.max(g.c0, t.c1 + 1) - 1)
    const beside = new Set<number>()
    for (const w of typed) if (w.r >= t.r0 && w.r <= r1) beside.add(w.c)
    let c1 = t.c1
    while (c1 < colEnd && beside.has(c1 + 1) && empty({ r0: t.r0, r1, c0: c1 + 1, c1: c1 + 1 })) c1++
    // a formula typed into a column that holds nothing else fills it
    let calc: { r: number; c: number; f: string } | undefined
    const w = written.length === 1 ? written[0] : undefined
    const end = r1 - t.totals
    if (w?.formula !== undefined && w.r >= first && w.r <= end && end > first && w.c >= t.c0 && w.c <= c1 && !totals(w.formula, t, w.c, first, end)) {
      let holds = false
      for (let r = first; r <= end && !holds; r++) holds = r !== w.r && filled(r, w.c)
      if (!holds) calc = { r: w.r, c: w.c, f: w.formula }
    }
    if (r1 === t.r1 && c1 === t.c1 && !calc) continue
    const down: [number, number] | undefined = r1 > t.r1 ? [t.r1 + 1, r1] : undefined
    const right: [number, number] | undefined = c1 > t.c1 ? [t.c1 + 1, c1] : undefined
    return { op: 'table', table: t.name, ...(down ? { down } : {}), ...(right ? { right } : {}), ...(calc ? { calc } : {}) }
  }
}

/**
 * How far table `t` takes in the rows `down` and the columns `right` of an operation, as the sheet is when it is applied:
 * only what still touches the table, not past what is in the way (`others`), and only as far as each row or column holds
 * something (the first new row may be empty: `Tab` adds one). So the work is that of the cells there are, whatever
 * range is named.
 */
export function reach(t: TableInfo, down: [number, number] | undefined, right: [number, number] | undefined, filled: (r: number, c: number) => boolean, others: Range[]): { r1: number; c1: number } {
  let { r1, c1 } = t
  if (down && !t.totals && down[0] <= t.r1 + 1) {
    let end = Math.min(down[1], MAX_ROWS - 1)
    for (const g of others) if (g.c0 <= t.c1 && g.c1 >= t.c0 && g.r1 > t.r1) end = Math.min(end, Math.max(g.r0, t.r1 + 1) - 1)
    const holds = (r: number) => {
      for (let c = t.c0; c <= t.c1; c++) if (filled(r, c)) return true
      return false
    }
    while (r1 < end && (r1 === t.r1 || holds(r1 + 1))) r1++
  }
  if (right && right[0] <= t.c1 + 1) {
    let end = Math.min(right[1], MAX_COL - 1)
    for (const g of others) if (g.r0 <= r1 && g.r1 >= t.r0 && g.c1 > t.c1) end = Math.min(end, Math.max(g.c0, t.c1 + 1) - 1)
    const holds = (c: number) => {
      for (let r = t.r0; r <= r1; r++) if (filled(r, c)) return true
      return false
    }
    while (c1 < end && holds(c1 + 1)) c1++
  }
  return { r1, c1 }
}

/** whether `i` is in one of the spans */
export const within = (spans: [number, number][], i: number) => spans.some(([a, b]) => i >= a && i <= b)

/** whether a `table` operation is one: rows and columns of a sheet, and a formula that reads. One from a room may say anything */
export function readableGrowth(op: Extract<SheetOp, { op: 'table' }>): boolean {
  const at = (n: unknown, max: number) => Number.isInteger(n) && (n as number) >= 0 && (n as number) < max
  const span = (s: unknown, max: number) => s === undefined || (Array.isArray(s) && s.length === 2 && at(s[0], max) && at(s[1], max) && s[0] <= s[1])
  const x = op.calc
  if (typeof op.table !== 'string' || !span(op.down, MAX_ROWS) || !span(op.right, MAX_COL) || !span(op.rows, MAX_ROWS)) return false
  if (x === undefined) return true
  if (!x || !at(x.r, MAX_ROWS) || !at(x.c, MAX_COL) || typeof x.f !== 'string' || x.f.length > MAX_FORMULA) return false
  try {
    parseFormula(x.f)
    return true
  } catch {
    return false
  }
}

/** the characters Excel lets a formula have */
const MAX_FORMULA = 8192

/** what is in the way of table `t`: `others` (merged cells, arrays, pivot tables, the sheet's filter) and the other tables */
export function obstacles(t: TableInfo, others: Range[], tables: TableInfo[]): Range[] {
  return [...others, ...tables.filter((x) => x.name !== t.name && x.sheet === t.sheet)]
}

/** the formulas of the calculated columns of a table's part, by the column's place (as the file spells them) */
export function calculatedColumns(xml: string): (string | undefined)[] {
  return kidsOf(kidOf(rootEl(parseRaw(xml)), 'tableColumns'), 'tableColumn').map((c) => {
    const f = kidOf(c, 'calculatedColumnFormula')
    return f ? textContent(f) : undefined
  })
}

const rangeText = (g: Range) => `${colName(g.c0)}${g.r0 + 1}:${colName(g.c1)}${g.r1 + 1}`

/**
 * A table's part with the cells `to` (its first cell stays; `totals`: its totals rows). Columns it gets are named as
 * `added` says, columns it loses are its last ones. `formulas`: the calculated column formula of a column by its place
 * (null: it has none).
 */
export function reshapeTable(xml: string, to: Range, totals: number, added: string[], formulas: Map<number, string | null>): string {
  const nodes = parseRaw(xml)
  const table = rootEl(nodes)
  const list = kidOf(table, 'tableColumns')
  if (!table || !list) return xml
  const P = prefixOf(table.q)
  setAttr(table, 'ref', rangeText(to))
  const width = to.c1 - to.c0 + 1
  let cols = kidsOf(list, 'tableColumn')
  if (cols.length > width) {
    const gone = new Set(cols.slice(width))
    list.c = list.c.filter((c) => !gone.has(c as RNode))
  } else {
    let id = Math.max(0, ...cols.map((c) => Number(getAttr(c, 'id')) || 0))
    const more = added.slice(0, width - cols.length).map((name) => el(P + 'tableColumn', { id: String(++id), name: encodeColumn(name) }))
    list.c.splice(list.c.indexOf(cols[cols.length - 1]) + 1, 0, ...more)
    list.self = false
  }
  cols = kidsOf(list, 'tableColumn')
  setAttr(list, 'count', String(cols.length))
  for (const [i, f] of formulas) {
    const col = cols[i]
    if (!col) continue
    col.c = col.c.filter((c) => !(isNode(c) && local(c.q) === 'calculatedColumnFormula'))
    if (f === null) continue
    // (the schema has it before the totals row formula and what else a column holds)
    const node = el(P + 'calculatedColumnFormula', {}, [escText(f)])
    col.c.unshift(node)
    col.self = false
  }
  const filter = kidOf(table, 'autoFilter')
  if (filter) {
    setAttr(filter, 'ref', rangeText({ ...to, r1: to.r1 - totals }))
    filter.c = filter.c.filter((c) => !(isNode(c) && local(c.q) === 'filterColumn' && Number(getAttr(c, 'colId') ?? 0) >= width))
  }
  return serialize(nodes)
}
