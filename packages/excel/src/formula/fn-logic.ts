/** Logical and information functions. */
import { A, guard, INF, L, pick, S, spread, visit, type Ev, type FnDef } from './fn'
import type { Ast } from './parser'
import { ERR, ERROR_CODES, ERROR_TYPE_EXTRA, FormulaError, type Value } from './types'
import { ArrayV, bool, compare, int, num, RangeV, toBool, toNum, valueEq, type Val } from './values'

/** N and T take a reference: in the older formula language a range gives them its first cell (not the one of the formula's row). */
function firstCell(def: FnDef): FnDef {
  if (def.kind !== 'eager') return def
  return { ...def, fn: (a: Val[], ev: Ev, top: boolean) => def.fn(a[0] instanceof RangeV && ev.intersects() ? [ev.cell(a[0].sheet, a[0].r0, a[0].c0)] : a, ev, top) }
}

/** Evaluate an argument of a pass-through function (missing => 0). */
const arg = (a: Ast, ev: Ev, top: boolean): Val => (a.type === 'missing' ? 0 : ev.evaluate(a, top))

function logicals(args: Val[], ev: Ev): boolean[] {
  const out: boolean[] = []
  for (const a of args)
    visit(
      a,
      ev,
      (v) => {
        if (typeof v === 'boolean') out.push(v)
        else if (typeof v === 'number') out.push(v !== 0)
        else if (v instanceof FormulaError) throw v
      },
      (v) => out.push(bool(v)),
    )
  if (!out.length) throw ERR.VALUE
  return out
}

/**
 * Each element of `picked` names the argument its own element of the result is taken from (or is the error it is).
 * An argument is computed once, and only when an element names it.
 */
function chosen(a: Ast[], picked: Value[][], ev: Ev): Val {
  const vals = new Map<number, Value | Value[][]>()
  let h = picked.length
  let w = picked[0].length
  for (const row of picked) {
    for (const k of row) {
      if (typeof k !== 'number' || vals.has(k)) continue
      const v = ev.operand(arg(a[k], ev, false), false)
      vals.set(k, v)
      if (Array.isArray(v)) {
        h = Math.max(h, v.length)
        w = Math.max(w, v[0].length)
      }
    }
  }
  return spread(ev, h, w, (i, j) => {
    const k = pick(picked, i, j)
    const v = typeof k === 'number' ? vals.get(k)! : k
    return Array.isArray(v) ? pick(v, i, j) : v
  })
}

/**
 * IFS and SWITCH once a test is an array: each element takes the value of the first test that holds for it. `tests`
 * are the arguments at `at`, the value of each the argument after it; `holds` says whether a test does (an error: the
 * element's result), and `none` is what an element takes when no test holds.
 */
function firstOf(a: Ast[], at: number[], tests: (Value | Value[][])[], holds: (test: Value, i: number, j: number) => boolean | FormulaError, none: number | FormulaError, shape: Value[][], ev: Ev): Val {
  const grids = tests.map((t) => (Array.isArray(t) ? t : [[t]]))
  const h = Math.max(shape.length, ...grids.map((g) => g.length))
  const w = Math.max(shape[0].length, ...grids.map((g) => g[0].length))
  const picked = Array.from({ length: h }, (_, i) =>
    Array.from({ length: w }, (_, j): Value => {
      for (let k = 0; k < grids.length; k++) {
        const is = holds(pick(grids[k], i, j), i, j)
        if (is instanceof FormulaError) return is
        if (is) return at[k] + 1
      }
      return none
    }),
  )
  return chosen(a, picked, ev)
}

/** IF; element-wise when the condition is an array (array formulas). */
const IF = L(2, 3, (a, ev, top) => {
  const cond = ev.operand(ev.evaluate(a[0], top), top || ev.intersects())
  const thenA = a[1]
  const elseA = a[2] as Ast | undefined
  if (!Array.isArray(cond)) {
    const b = toBool(cond)
    if (b instanceof FormulaError) return b
    if (b) return arg(thenA, ev, top)
    return elseA ? arg(elseA, ev, top) : false
  }
  const t = ev.operand(arg(thenA, ev, false), false)
  const f = elseA ? ev.operand(arg(elseA, ev, false), false) : false
  const out = cond.map((row, i) =>
    row.map((c, j): Value => {
      const b = toBool(c)
      if (b instanceof FormulaError) return b
      const src = b ? t : f
      return Array.isArray(src) ? pick(src, i, j) : src
    }),
  )
  return new ArrayV(out)
})

/** IFERROR / IFNA; element-wise over arrays. */
function iferror(naOnly: boolean) {
  return L(2, 2, (a, ev, top) => {
    const raw = ev.evaluate(a[0], top)
    const v = ev.operand(raw, top || ev.intersects())
    const hit = (x: Value) => x instanceof FormulaError && (!naOnly || x.code === '#N/A')
    if (Array.isArray(v)) {
      if (!v.some((row) => row.some(hit))) return raw
      const alt = ev.scalar(arg(a[1], ev, false))
      return new ArrayV(v.map((row) => row.map((x) => (hit(x) ? alt : x))))
    }
    return hit(v) ? arg(a[1], ev, top) : v
  })
}

export const LOGIC: Record<string, FnDef> = {
  IF,
  // names for values inside one formula, and functions made of formulas (the evaluator keeps the names)
  LET: L(3, INF, (a, ev, top) => ev.letIn(a, top)),
  LAMBDA: L(1, INF, (a, ev) => ev.lambda(a)),
  ISOMITTED: L(1, 1, (a, ev) => ev.omitted(a[0])),
  IFS: L(2, INF, (a, ev, top) => {
    if (a.length % 2) return ERR.VALUE
    const test = (i: number) => ev.single(ev.evaluate(a[i], top), top)
    for (let i = 0; i < a.length; i += 2) {
      const c = test(i)
      if (Array.isArray(c)) {
        // (the tests before it held for no element)
        const at = Array.from({ length: (a.length - i) / 2 }, (_, k) => i + 2 * k)
        const tests = at.map((j) => (j === i ? c : guard(() => test(j))))
        return firstOf(a, at, tests, (t) => toBool(t), ERR.NA, c, ev)
      }
      if (c instanceof FormulaError) return c
      if (bool(c)) return arg(a[i + 1], ev, top)
    }
    return ERR.NA
  }),
  IFERROR: iferror(false),
  IFNA: iferror(true),
  AND: A(1, INF, (a, ev) => logicals(a, ev).every(Boolean)),
  OR: A(1, INF, (a, ev) => logicals(a, ev).some(Boolean)),
  XOR: A(1, INF, (a, ev) => logicals(a, ev).filter(Boolean).length % 2 === 1),
  NOT: S(1, 1, ([x]) => !bool(x)),
  TRUE: A(0, 0, () => true),
  FALSE: A(0, 0, () => false),
  SWITCH: L(3, INF, (a, ev, top) => {
    const x = ev.single(ev.evaluate(a[0], top), top)
    if (!Array.isArray(x) && x instanceof FormulaError) return x
    const match = (i: number) => ev.single(arg(a[i], ev, top), top)
    const same = (y: Value, v: Value) => valueEq(y, v) || (y === null && compare(y, v) === 0)
    let i = 1
    for (; i + 1 < a.length; i += 2) {
      const v = match(i)
      if (Array.isArray(x) || Array.isArray(v)) {
        const at = Array.from({ length: Math.floor((a.length - i) / 2) }, (_, k) => i + 2 * k)
        const tests = at.map((j) => (j === i ? v : guard(() => match(j))))
        const grid = Array.isArray(x) ? x : [[x]]
        const holds = (t: Value, r: number, c: number) => {
          const y = pick(grid, r, c)
          return y instanceof FormulaError ? y : t instanceof FormulaError ? t : same(y, t)
        }
        return firstOf(a, at, tests, holds, a.length % 2 ? ERR.NA : a.length - 1, grid, ev)
      }
      if (v instanceof FormulaError) return v
      if (same(x as Value, v)) return arg(a[i + 1], ev, top)
    }
    return i < a.length ? arg(a[i], ev, top) : ERR.NA
  }),
  CHOOSE: L(2, INF, (a, ev, top) => {
    const sel = ev.operand(ev.evaluate(a[0], top), top || ev.intersects())
    if (!Array.isArray(sel)) {
      const i = int(sel)
      if (i < 1 || i >= a.length) return ERR.VALUE
      return arg(a[i], ev, top)
    }
    // an array of indexes: each cell takes from the value it names, that value's own cell there when it is an array.
    // CHOOSE({1,2},names,ids) is names and ids side by side (a table for VLOOKUP to look up to the left).
    const picked = sel.map((row) =>
      row.map((x): Value => {
        const n = toNum(x)
        if (n instanceof FormulaError) return n
        const k = Math.trunc(n)
        return k < 1 || k >= a.length ? ERR.VALUE : k
      }),
    )
    return chosen(a, picked, ev)
  }),

  ISBLANK: S(1, 1, ([x]) => x === null),
  ISNUMBER: S(1, 1, ([x]) => typeof x === 'number'),
  ISTEXT: S(1, 1, ([x]) => typeof x === 'string'),
  ISNONTEXT: S(1, 1, ([x]) => typeof x !== 'string'),
  ISLOGICAL: S(1, 1, ([x]) => typeof x === 'boolean'),
  ISERROR: S(1, 1, ([x]) => x instanceof FormulaError),
  ISERR: S(1, 1, ([x]) => x instanceof FormulaError && x.code !== '#N/A'),
  ISNA: S(1, 1, ([x]) => x instanceof FormulaError && x.code === '#N/A'),
  ISEVEN: S(1, 1, ([x]) => Math.trunc(num(x)) % 2 === 0),
  ISODD: S(1, 1, ([x]) => Math.abs(Math.trunc(num(x))) % 2 === 1),
  NA: A(0, 0, () => ERR.NA),
  'ERROR.TYPE': S(1, 1, ([x]) => (x instanceof FormulaError ? (ERROR_TYPE_EXTRA[x.code] ?? ERROR_CODES.indexOf(x.code) + 1) : ERR.NA)),
  N: firstCell(
    S(1, 1, ([x]) => {
      if (x instanceof FormulaError) return x
      return typeof x === 'number' ? x : typeof x === 'boolean' ? (x ? 1 : 0) : 0
    }),
  ),
  T: firstCell(S(1, 1, ([x]) => (x instanceof FormulaError ? x : typeof x === 'string' ? x : ''))),
}
