/** Variable-size axis (rows or columns): default size + sparse overrides, O(log n) lookups. */
export class Axis {
  count = 0
  /** how many sizes were set: what was found from the sizes is found again when it moves on */
  version = 0
  private custom = new Map<number, number>()
  private keys: number[] = []
  private cum: number[] = [] // cumulative delta (size - def) up to and including keys[i]
  private dirty = false
  private from = 0
  /** what the first `from` take, were they shown */
  private before = 0

  constructor(public def: number) {}

  /** how many at the start are out of view (`FrozenPanes.top`): of no size here, whatever they are given */
  get skip() {
    return this.from
  }

  set skip(n: number) {
    if (n === this.from) return
    this.from = n
    this.version++
    this.dirty = true
  }

  /** the same axis with all of it in view: the sheet as it is printed */
  whole(): Axis {
    if (!this.from) return this
    const all = new Axis(this.def)
    all.count = this.count
    for (const [i, size] of this.custom) all.set(i, size)
    return all
  }

  set(i: number, size: number) {
    this.version++
    if (size === this.def) this.custom.delete(i)
    else this.custom.set(i, size)
    this.dirty = true
  }

  setRange(min: number, max: number, size: number) {
    const hi = Math.min(max, min + 20000)
    for (let i = min; i <= hi; i++) this.set(i, size)
  }

  private build() {
    if (!this.dirty) return
    this.keys = [...this.custom.keys()].sort((a, b) => a - b)
    let acc = 0
    this.cum = this.keys.map((k) => (acc += this.custom.get(k)! - this.def))
    this.dirty = false
    this.before = this.from ? this.start(this.from) : 0
  }

  /** the room it takes in the view: none when it is hidden, or out of view above or before the frozen ones */
  size(i: number): number {
    return i < this.from ? 0 : this.own(i)
  }

  /** the size it has in the sheet, in view or not */
  own(i: number): number {
    return this.custom.get(i) ?? this.def
  }

  /** whether it is hidden (one that is only out of view is not) */
  hidden(i: number): boolean {
    return this.own(i) === 0
  }

  /** Start offset of index i. */
  pos(i: number): number {
    this.build()
    return i <= this.from ? 0 : this.start(i) - this.before
  }

  private start(i: number): number {
    let lo = 0
    let hi = this.keys.length - 1
    let k = -1
    while (lo <= hi) {
      const mid = lo + Math.floor((hi - lo) / 2)
      if (this.keys[mid] < i) {
        k = mid
        lo = mid + 1
      } else hi = mid - 1
    }
    return i * this.def + (k >= 0 ? this.cum[k] : 0)
  }

  total(): number {
    return this.pos(this.count)
  }

  /** Index containing offset px (clamped to [0, count-1]). */
  index(px: number): number {
    if (px <= 0 || Number.isNaN(px) || !Number.isSafeInteger(this.count)) return this.from < this.count ? this.from : 0
    let lo = 0
    let hi = Math.max(0, this.count - 1)
    while (lo < hi) {
      // Bitwise midpoints overflow at 2^31; large CSV axes intentionally exceed Excel's limits.
      const mid = lo + Math.ceil((hi - lo) / 2)
      if (this.pos(mid) <= px) lo = mid
      else hi = mid - 1
    }
    return lo
  }
}
