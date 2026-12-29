/** Enter and Tab within a selected block: the active cell goes round it, the block stays selected. */
import type { Merge, Range } from '../../../../excel/src/types'

export interface Block {
  /** the cells selected */
  rect: Range
  /** how far it goes past them, where it is whole columns or rows: they have more cells than the sheet has filled */
  end: { r: number; c: number }
  merges: readonly Merge[]
  /** whether row / column `i` is hidden */
  hidden: (axis: 'row' | 'col', i: number) => boolean
}

/**
 * The cell after `at`: down its column and on in the next one (`down`: Enter), or along its row and on in the next one
 * (Tab); `back` the other way. After the last cell comes the first. Hidden rows and columns are passed over, and of a
 * merged cell only its first one counts. `at` itself when the block shows no other cell.
 */
export function nextCell(block: Block, at: { r: number; c: number }, down: boolean, back: boolean): { r: number; c: number } {
  const { rect, end, merges, hidden } = block
  // (going back starts from the last cell there is, not from the end of the sheet)
  const to = back ? { r: Math.max(rect.r1, at.r), c: Math.max(rect.c1, at.c) } : { r: Math.max(rect.r1, end.r), c: Math.max(rect.c1, end.c) }
  // `i` runs along the line, `k` from line to line
  const [i0, i1, k0, k1] = down ? [rect.r0, to.r, rect.c0, to.c] : [rect.c0, to.c, rect.r0, to.r]
  const [along, across] = down ? (['row', 'col'] as const) : (['col', 'row'] as const)
  const step = back ? -1 : 1
  let [i, k] = down ? [at.r, at.c] : [at.c, at.r]
  const [i9, k9] = [i, k]
  for (let round = false; ; ) {
    i += step
    if (i < i0 || i > i1 || hidden(across, k)) {
      i = back ? i1 : i0
      k += step
      if (k < k0 || k > k1) {
        // (round twice: nothing else is shown)
        if (round) return at
        round = true
        k = back ? k1 : k0
      }
      if (hidden(across, k)) continue
    }
    if (i === i9 && k === k9) return at
    if (hidden(along, i)) continue
    const [r, c] = down ? [i, k] : [k, i]
    const m = merges.find((x) => r >= x.r0 && r <= x.r1 && c >= x.c0 && c <= x.c1)
    if (!m || (m.r0 === r && m.c0 === c)) return { r, c }
    // past the rest of the merged cell, or back to its first one
    if (!back) i = down ? m.r1 : m.c1
    else i = (down ? m.r0 : m.c0) + ((down ? m.c0 === c : m.r0 === r) ? 1 : 0)
  }
}
