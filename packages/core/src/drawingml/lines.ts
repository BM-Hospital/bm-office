/**
 * Compound lines (`a:ln cmpd`): the lines of one outline side by side, each the outline moved to one side of it. The
 * screen and the PDF draw the same paths.
 */
import type { Seg } from '../draw/types'

/** for each line of a kind: its width and how far off the outline it runs, as parts of the line's whole width */
const COMPOUND: Record<string, [w: number, off: number][]> = Object.assign(Object.create(null), {
  dbl: [[1 / 3, 1 / 3], [1 / 3, -1 / 3]],
  thickThin: [[3 / 5, 1 / 5], [1 / 5, -2 / 5]],
  thinThick: [[1 / 5, 2 / 5], [3 / 5, -1 / 5]],
  tri: [[1 / 6, 5 / 12], [1 / 3, 0], [1 / 6, -5 / 12]],
})

export const isCompound = (cmpd: string | undefined): boolean => !!cmpd && cmpd in COMPOUND

type Pt = { x: number; y: number }

/** an outline as polylines: curves in 16 steps */
function flatten(d: Seg[]): { pts: Pt[]; closed: boolean }[] {
  const out: { pts: Pt[]; closed: boolean }[] = []
  let cur: { pts: Pt[]; closed: boolean } | undefined
  const add = (p: Pt) => {
    const last = cur!.pts[cur!.pts.length - 1]
    if (!last || Math.hypot(p.x - last.x, p.y - last.y) > 1e-6) cur!.pts.push(p)
  }
  for (const s of d) {
    if (s.k === 'M') out.push((cur = { pts: [{ x: s.x, y: s.y }], closed: false }))
    else if (!cur) continue
    else if (s.k === 'L') add({ x: s.x, y: s.y })
    else if (s.k === 'C') {
      const a = cur.pts[cur.pts.length - 1]
      for (let i = 1; i <= 16; i++) {
        const t = i / 16
        const u = 1 - t
        add({ x: u * u * u * a.x + 3 * u * u * t * s.x1 + 3 * u * t * t * s.x2 + t * t * t * s.x, y: u * u * u * a.y + 3 * u * u * t * s.y1 + 3 * u * t * t * s.y2 + t * t * t * s.y })
      }
    } else cur.closed = true
  }
  for (const c of out) {
    const a = c.pts[0]
    const b = c.pts[c.pts.length - 1]
    if (c.pts.length > 2 && Math.hypot(a.x - b.x, a.y - b.y) < 1e-3) c.pts.pop(), (c.closed = true)
  }
  return out.filter((c) => c.pts.length > 1)
}

/** a polyline moved `off` px to the left of the way it runs, its corners mitred (a sharp one at most four times `off`) */
function moved({ pts, closed }: { pts: Pt[]; closed: boolean }, off: number): Seg[] {
  const n = pts.length
  const normal = (i: number): Pt | undefined => {
    if (!closed && (i < 0 || i >= n - 1)) return undefined
    const a = pts[(i + n) % n]
    const b = pts[(i + 1 + n) % n]
    const len = Math.hypot(b.x - a.x, b.y - a.y) || 1
    return { x: (b.y - a.y) / len, y: -(b.x - a.x) / len }
  }
  const out: Seg[] = pts.map((p, i) => {
    const a = normal(i - 1) ?? normal(i)!
    const b = normal(i) ?? a
    const k = off / Math.max(1 + a.x * b.x + a.y * b.y, 0.125)
    return { k: i ? 'L' : 'M', x: p.x + (a.x + b.x) * k, y: p.y + (a.y + b.y) * k }
  })
  if (closed) out.push({ k: 'Z' })
  return out
}

/** the lines a compound line of width `w` along `d` is drawn as */
export function compoundLines(d: Seg[], w: number, cmpd: string): { d: Seg[]; w: number }[] {
  const parts = flatten(d)
  return (COMPOUND[cmpd] ?? []).map(([k, off]) => ({ d: parts.flatMap((p) => moved(p, off * w)), w: k * w }))
}

export const pathData = (d: Seg[]): string =>
  d.map((s) => (s.k === 'Z' ? 'Z' : s.k === 'C' ? `C${[s.x1, s.y1, s.x2, s.y2, s.x, s.y].map((v) => +v.toFixed(2)).join(' ')}` : `${s.k}${+s.x.toFixed(2)} ${+s.y.toFixed(2)}`)).join(' ')
