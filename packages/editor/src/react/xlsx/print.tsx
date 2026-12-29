import { Fragment, type CSSProperties, type ReactNode } from 'react'
import { byCell, sparklineEl } from './sparklines'
import type { DocumentClient } from '../../core/worker/client'
import type { ShownSigns } from '../../../../core/src/charts/numfmt'
import type { CellOut, Merge, WorkbookMeta } from '../../../../excel/src/types'
import type { Printable } from '../file/print'
import { edgeBorder, facingBorder, lineOf, type BorderLine, type Side } from '../../../../excel/src/format/borders'
import type { Axis } from './axis'
import { condDecor, ICON_ROOM, lookAt, lookCss, type Looks } from './cond'
import { fitCell, fontPx } from './fit'
import { indentOf } from '../../../../excel/src/layout/fit'
import { fontOf, lineWidth, runCss, wrapHeights } from './measure'
import { oneLine, oneLineAt } from '../../../../excel/src/layout/rowfit'
import { acrossEnd, cellAlign, fills, fillTimes, mayRunOver, readsRtl, spreadPitch } from '../../../../excel/src/format/textrun'
import { cssColor, cssPaint } from '../../../../core/src/graphics/color'
import { dict } from '../../../../core/src/utils/dict'
import { findLinks, openHref } from '../../../../core/src/utils/url'
import { type Strings } from '../strings/en'

export interface SheetLayout {
  rows: number
  cols: number
  rowAxis: Axis
  colAxis: Axis
  merges: Merge[]
  /** the columns that have a format of their own: [first, last, style index] */
  colStyles?: [number, number, number][]
  gridLines: boolean
  done: boolean
  /** why the sheet did not load completely */
  error?: string
}

const CHUNK = 2000
const MAX_PRINT_ROWS = 20_000
/** Rows per `<table>`: Chrome paginates one long table in worse than linear time; short tables stay linear. */
const TABLE_ROWS = 100
/** printable width (px) of portrait / landscape paper after margins (A4 and Letter) */
const PORTRAIT_W = 700
const LANDSCAPE_W = 960

async function sheetRows(client: DocumentClient, sheet: () => number, rows: number, signs?: ShownSigns): Promise<{ data: Map<number, CellOut[]>; looks: Looks; rowStyles: Map<number, number> }> {
  const out = new Map<number, CellOut[]>()
  const looks: Looks = new Map()
  const rowStyles = new Map<number, number>()
  for (let r0 = 0; r0 < rows; r0 += CHUNK) {
    const b = await client.call('xlsx.block', sheet(), r0, Math.min(rows, r0 + CHUNK), true, signs)
    for (const row of b.rows) {
      out.set(row.r, row.cells)
      if (row.cf) looks.set(row.r, row.cf)
      if (row.s) rowStyles.set(row.r, row.s)
    }
  }
  return { data: out, looks, rowStyles }
}

/** the addresses the cells of the sheet lead to, by cell (row * 16384 + column): those a browser may open */
async function sheetHrefs(client: DocumentClient, sheet: () => number, rows: number): Promise<Map<number, string>> {
  const out = new Map<number, string>()
  for (let r0 = 0; r0 < rows; r0 += CHUNK) {
    for (const [r, c, address] of await client.call('xlsx.hrefs', sheet(), r0, Math.min(rows, r0 + CHUNK))) {
      const href = openHref(address)
      if (href) out.set(r * 16384 + c, href)
    }
  }
  return out
}

/** the text of a cell with the web and mail addresses in it made links; `own`: the cell has a color of its own */
function withLinks(text: string, raw: string, wraps: boolean, own: boolean): ReactNode {
  const out: ReactNode[] = []
  let at = 0
  for (const l of findLinks(raw)) {
    const href = openHref(l.href)
    if (!href) continue
    const [start, end] = wraps ? [l.start, l.end] : [oneLineAt(raw, l.start), oneLineAt(raw, l.end)]
    if (start > at) out.push(text.slice(at, start))
    out.push(
      <a key={start} href={href} className={own ? 'de-xlink de-xlink-own' : 'de-xlink'}>
        {text.slice(start, end)}
      </a>,
    )
    at = end
  }
  if (!out.length) return text
  if (at < text.length) out.push(text.slice(at))
  return out
}

/**
 * A sheet on paper, as the engine lays it out (print area, paper, scaling, titles, breaks, header and footer, charts
 * and pictures): the PDF file when `pdf` is asked and the engine can write it, else its pages to print. `signal` gives
 * the pages up.
 */
export async function sheetPaper(client: DocumentClient, sheet: number, pdf: boolean, title: string, t: Strings, signs?: ShownSigns, signal?: AbortSignal): Promise<Printable | Blob> {
  signal?.throwIfAborted()
  // (the sheet on screen is printed, also one of a file whose sheets are all hidden)
  const pages = client.call('pages.svg', { sheets: [sheet], hidden: true, pdf, title, shown: signs, timeZone: Intl.DateTimeFormat().resolvedOptions().timeZone })
  const given = new Promise<never>((_, reject) => {
    signal?.addEventListener('abort', () => (client.call('pages.cancel').catch(() => {}), reject(signal.reason)), { once: true })
  })
  const out = await Promise.race([pages, given])
  if ('pdf' in out) return out.pdf
  // (one sheet, one paper: its pages' size is the paper's, and they hold their own margins)
  const { w, h } = out.pages[0]
  return {
    node: null,
    paper: out.pages,
    size: `${w}px ${h}px`,
    margin: '0',
    fonts: out.fonts,
    notice: out.total > out.pages.length ? t.xlsx.printOnlyFirstPages(out.pages.length, out.total, t.locale) : undefined,
  }
}

const MAX_ROW = 1_048_575
const MAX_COL = 16_383
const SIDES: Side[] = ['borderTop', 'borderBottom', 'borderLeft', 'borderRight']

/** the lines a place gives its sides, in the order of `SIDES` */
type Lines = (BorderLine | undefined)[]

/** the shown row or column before and after each of 0 … `last`: found once, however many are hidden */
function neighbours(axis: Axis, last: number, max: number): { prev: Int32Array; next: Int32Array } {
  const prev = new Int32Array(last + 1)
  const next = new Int32Array(last + 1)
  for (let i = 0, had = -1; i <= last; i++) {
    prev[i] = had
    if (axis.size(i) > 0) had = i
  }
  let had = last + 1
  while (had <= max && axis.size(had) === 0) had++
  for (let i = last; i >= 0; i--) {
    next[i] = had > max ? -1 : had
    if (axis.size(i) > 0) had = i
  }
  return { prev, next }
}

/**
 * Gives each `<td>` the line its edges show by the grid's rule (`borders.ts`), so that the two cells of an edge say the
 * same: left to collapsed CSS borders, the left or upper of two alike wins, a gridline beats a dotted line, and a
 * table's line is not told from a cell's. Undefined when nothing on the sheet has a border.
 */
function borderSettler(l: SheetLayout, meta: WorkbookMeta, data: Map<number, CellOut[]>, looks: Looks, rowStyles: Map<number, number>, lastR: number, lastC: number) {
  const bordered = (css: object | undefined) => !!css && SIDES.some((side) => side in css)
  if (!meta.styles.some(bordered) && ![...looks.values()].some((runs) => runs.some((run) => bordered(run[2].css)))) return undefined
  const rows = neighbours(l.rowAxis, lastR, MAX_ROW)
  const cols = neighbours(l.colAxis, lastC, MAX_COL)

  // what each place says of its sides, found once; places of one format share it
  const ofStyle: Lines[] = []
  const styleLines = (si: number) => (ofStyle[si] ??= SIDES.map((side) => lineOf(meta.styles[si], side)))
  const read: { cells: Map<number, number>; rest: number | undefined; lines: Lines[] }[] = []
  const own = (r: number, c: number): Lines => {
    const row = (read[r] ??= { cells: new Map(data.get(r)?.map((x) => [x[0], x[2] ?? 0])), rest: rowStyles.get(r), lines: [] })
    let out = row.lines[c]
    if (!out) {
      out = styleLines(row.cells.get(c) ?? (row.rest || l.colStyles?.find(([min, max]) => min <= c && c <= max)?.[2] || 0))
      const said = looks.size ? lookAt(looks.get(r), c)?.css : undefined
      if (said && bordered(said)) out = SIDES.map((side, i) => (said[side] !== undefined ? lineOf(said, side) : out![i]))
      row.lines[c] = out
    }
    return out
  }
  const ownSide = (r: number, c: number, side: Side) => own(r, c)[SIDES.indexOf(side)]

  const merged = new Map<number, Merge>()
  const endR = Math.max(lastR, rows.next[lastR] ?? 0)
  const endC = Math.max(lastC, cols.next[lastC] ?? 0)
  for (const m of l.merges) for (let r = m.r0; r <= Math.min(m.r1, endR); r++) for (let c = m.c0; c <= Math.min(m.c1, endC); c++) merged.set(r * 16384 + c, m)
  /** what (r, c) says of its side `SIDES[i]`, which it turns to the row or column `next` */
  const facing = (r: number, c: number, i: number, next: number) => {
    const m = merged.size ? merged.get(r * 16384 + c) : undefined
    return m ? facingBorder(r, c, SIDES[i], next, m, ownSide) : own(r, c)[i]
  }
  /** the line of the edge at side `SIDES[i]` of (r, c): top, bottom, left, right */
  const edge = (r: number, c: number, i: number): BorderLine | undefined => {
    const down = i < 2
    const before = i === 0 || i === 2
    const n = down ? (before ? rows.prev[r] : rows.next[r]) : before ? cols.prev[c] : cols.next[c]
    if (n < 0) return facing(r, c, i, (down ? r : c) + (before ? -1 : 1))
    const mine = facing(r, c, i, n)
    const other = down ? facing(n, c, i ^ 1, r) : facing(r, n, i ^ 1, c)
    return before ? edgeBorder(other, mine) : edgeBorder(mine, other)
  }
  const written = new Map<BorderLine, string>()
  const css = (b: BorderLine | undefined) => {
    if (!b) return undefined
    let out = written.get(b)
    if (out === undefined) written.set(b, (out = `${b.w}px ${b.style} ${b.color}`))
    return out
  }
  const put = (style: Record<string, unknown>, side: Side, line: string | undefined) => {
    if (line !== undefined) style[side] = line
    else if (style[side] !== undefined) delete style[side]
  }
  return (style: Record<string, unknown>, r: number, c: number, m: Merge | undefined) => {
    if (style.weakSides !== undefined) delete style.weakSides
    if (!m) {
      for (let i = 0; i < 4; i++) put(style, SIDES[i], css(edge(r, c, i)))
      return
    }
    // (the rows and columns the `<td>` of a merged cell covers)
    const rs = [r]
    const cs = [c]
    for (let i = r + 1; i <= Math.min(m.r1, lastR); i++) if (l.rowAxis.size(i) > 0) rs.push(i)
    for (let i = c + 1; i <= Math.min(m.c1, lastC); i++) if (l.colAxis.size(i) > 0) cs.push(i)
    SIDES.forEach((side, i) => {
      const along = i < 2 ? cs.map((c) => css(edge(rs[i ? rs.length - 1 : 0], c, i))) : rs.map((r) => css(edge(r, cs[i === 3 ? cs.length - 1 : 0], i)))
      // where a merged cell's side has not one line, the cells across say each their part
      put(style, side, along.some((x) => x !== along[0]) ? 'none' : along[0])
    })
  }
}

/** Shown values of the sheet as CSV / TSV (UTF-8 BOM for CSV so Excel reads accents). */
const VALIGN: Record<string, CSSProperties['verticalAlign']> = dict({ 'flex-start': 'top', center: 'middle', 'flex-end': 'bottom' })

/**
 * The sheet as a table (used range, hidden rows / columns left out), fitted to the paper width. `web`: for a web page,
 * whose cells are links where the sheet's are.
 */
export async function sheetPrintable(client: DocumentClient, sheet: () => number, l: SheetLayout, meta: WorkbookMeta, t: Strings, signs?: ShownSigns, web = false): Promise<Printable> {
  if (!l.done) throw new Error(t.xlsx.sheetLoading)
  // (the rows that did not arrive would be gone from the file made, without a word)
  if (l.error) throw new Error(t.xlsx.notAllLoaded(l.rows, t.locale))
  const { data, looks, rowStyles } = await sheetRows(client, sheet, Math.min(l.rows, MAX_PRINT_ROWS), signs)
  const hrefs = web ? await sheetHrefs(client, sheet, Math.min(l.rows, MAX_PRINT_ROWS)) : undefined
  const sparks = byCell(await client.call('xlsx.sparklines', sheet()))
  // (rows out of view above frozen ones are printed all the same)
  l = { ...l, rowAxis: l.rowAxis.whole(), colAxis: l.colAxis.whole() }
  let lastR = -1
  let lastC = -1
  for (const [r, cells] of data) {
    for (const c of cells) {
      if (c[1] === '' && !c[2]) continue
      lastR = Math.max(lastR, r)
      lastC = Math.max(lastC, c[0])
    }
  }
  for (const s of sparks.list) if (s.r < MAX_PRINT_ROWS) (lastR = Math.max(lastR, s.r)), (lastC = Math.max(lastC, s.c))
  const merges = l.merges.filter((m) => m.r0 <= lastR && m.c0 <= lastC)
  for (const m of merges) {
    lastR = Math.max(lastR, Math.min(m.r1, MAX_PRINT_ROWS - 1))
    lastC = Math.max(lastC, m.c1)
  }
  const cols: number[] = []
  for (let c = 0; c <= lastC; c++) if (l.colAxis.size(c) > 0) cols.push(c)
  const anchors = new Map<number, Merge>()
  const covered = new Set<number>()
  const key = (r: number, c: number) => r * 16384 + c
  // a row may start a new table unless a merge runs across it
  const across = new Int32Array(lastR + 2)
  const firstShown = (axis: Axis, a: number, b: number) => {
    while (a < b && axis.size(a) === 0) a++
    return a
  }
  for (const m of merges) {
    const r1 = Math.min(m.r1, lastR)
    // (written where it begins to show: its first row or column may be hidden)
    const at = key(firstShown(l.rowAxis, m.r0, r1), firstShown(l.colAxis, m.c0, Math.min(m.c1, lastC)))
    anchors.set(at, m)
    for (let r = m.r0; r <= r1; r++) for (let c = m.c0; c <= m.c1; c++) if (key(r, c) !== at) covered.add(key(r, c))
    if (r1 > m.r0) {
      across[m.r0 + 1]++
      across[r1 + 1]--
    }
  }
  const visibleIn = (axis: Axis, a: number, b: number) => {
    let n = 0
    for (let i = a; i <= b; i++) if (axis.size(i) > 0) n++
    return Math.max(1, n)
  }

  const colStyle = Array.from({ length: lastC + 1 }, (_, c) => l.colStyles?.find(([min, max]) => min <= c && c <= max)?.[2] ?? 0)
  /** the format of a place without a cell: that of its row, else of its column */
  const placeStyle = (r: number, c: number) => rowStyles.get(r) || colStyle[c]
  const settle = borderSettler(l, meta, data, looks, rowStyles, lastR, lastC)
  const base = meta.baseFont as Record<string, string>
  const basePx = fontPx(base.fontSize, 14.67)
  const tables: ReactNode[][] = []
  let trs: ReactNode[] = []
  let inMerge = 0
  /** by column, whether the `<td>` last written there has a line under it */
  const under: boolean[] = []
  for (let r = 0; r <= lastR; r++) {
    inMerge += across[r]
    if (!inMerge && trs.length >= TABLE_ROWS) {
      tables.push(trs)
      trs = []
    }
    const h = l.rowAxis.size(r)
    if (!h) continue
    const cells = new Map((data.get(r) ?? []).map((c) => [c[0], c]))
    const tds: ReactNode[] = []
    cols.forEach((c, k) => {
      if (covered.has(key(r, c))) return
      const m = anchors.get(key(r, c))
      const cell = m ? data.get(m.r0)?.find((x) => x[0] === m.c0) : cells.get(c)
      const [, value = '', si = placeStyle(m?.r0 ?? r, m?.c0 ?? c), kind = 0, format, parts, , filled] = cell ?? []
      const look = m ? lookAt(looks.get(m.r0), m.c0) : lookAt(looks.get(r), c)
      const raw = look?.text ?? value
      const color = look?.css?.color !== undefined ? undefined : look?.text !== undefined ? look.color : format
      const { textAlign, textRotate: _rot, shrinkToFit, centerAcross: _across, fillText: _fill, distributed, valignSpread, alignItems, whiteSpace, direction, ...rest } = (lookCss(meta.styles[si], look) ?? {}) as Record<string, string | number>
      const taken = look?.icon && !look.hide ? ICON_ROOM : 0
      // like the grid: fewer decimals or ### when a number does not fit
      const w = m ? l.colAxis.pos(Math.min(m.c1, lastC) + 1) - l.colAxis.pos(m.c0) : l.colAxis.size(c)
      const fitted = !look?.hide && kind === 1 && raw ? fitCell(raw, { w: w - taken - indentOf(rest), h: 0, format: look?.text === undefined ? meta.formats[si] : '0', px: fontPx(rest.fontSize, basePx), font: fontOf(rest, base, basePx), baseFont: fontOf({}, base, basePx), free: 6, whole: !!shrinkToFit, decimal: signs?.decimal }) : undefined
      const text = look?.hide ? '' : (fitted?.text ?? (whiteSpace ? raw : oneLine(raw)))
      // like the grid: a number format that fills the width has its parts at the two edges, the character it repeats
      // between: as often as there is room for, once the page is laid out (`fitText`)
      const fill = look?.text === undefined ? filled : look.fill
      let content: ReactNode = text
      // (each run of a rich text with its own font)
      const inRuns = !!parts && look?.text === undefined && !!text
      if (inRuns) content = parts.map((x, i) => <span key={i} style={runCss(x)}>{whiteSpace ? x.t : oneLine(x.t)}</span>)
      if (fitted?.squeeze) content = <span style={{ whiteSpace: 'pre', ...(shrinkToFit ? { fontSize: `${fitted.squeeze}em` } : { display: 'inline-block', transform: `scaleX(${fitted.squeeze})`, transformOrigin: 'left' }) }}>{text}</span>
      if (fill && !fitted?.squeeze && !look?.hide && text === raw && (text || fill[1].trim()))
        content = (
          <span className="de-spread">
            <span>{text.slice(0, fill[0])}</span>
            <span className="de-spread-gap">{fill[1].trim()}</span>
            <span>{text.slice(fill[0])}</span>
          </span>
        )
      const own = (lookCss(meta.styles[si], look) ?? {}) as Record<string, string | number>
      const rtl = readsRtl(own, kind, raw)
      const align = cellAlign(own, kind, raw)
      // like the grid: left-aligned text runs over empty neighbours (and past the last column)
      const next = cols[k + 1]
      /** nothing is in the way of a text there */
      const free = (at: number) => !cells.get(at)?.[1] && !covered.has(key(r, at)) && !anchors.has(key(r, at))
      let spill = !!text && !m && align === 'left' && !rtl && !whiteSpace && (next === undefined || free(next))
      // (a right-to-left one at the right runs over an empty neighbour before it)
      const prev = cols[k - 1]
      if (rtl && align === 'right') spill = !!text && !m && !whiteSpace && prev !== undefined && free(prev)
      // (as far as they are empty: what it is cut at, `fitText`, to the left under 0; past the first or last column it runs on)
      let over: number | undefined
      if (spill) {
        let j = rtl ? k - 1 : k + 1
        while (j >= 0 && j < cols.length && free(cols[j])) j += rtl ? -1 : 1
        if (cols[j] !== undefined) over = rtl ? l.colAxis.pos(cols[j] + 1) - l.colAxis.pos(c) : l.colAxis.pos(cols[j]) - l.colAxis.pos(c + 1)
      }
      // "Fill": the text again and again, over its cell or the empty ones after it set the same way
      if (text && !look?.hide && fills(own) && !fitted?.squeeze && !(fill && text === raw)) {
        let end = c
        if (!m && !taken && mayRunOver(own, kind)) {
          let last = c
          while (last < lastC && !cells.get(last + 1)?.[1] && !cells.get(last + 1)?.[6] && !covered.has(key(r, last + 1)) && !anchors.has(key(r, last + 1))) last++
          end = acrossEnd(c, last, (cc) => meta.styles[cells.get(cc)?.[2] ?? placeStyle(r, cc)], 'fillText')
        }
        const room = (end > c ? l.colAxis.pos(end + 1) - l.colAxis.pos(c) : w) - taken - indentOf(rest) - 6
        const times = fillTimes(lineWidth(text, own, base, basePx), room)
        spill = end > c
        over = undefined
        if (times > 1) content = inRuns ? Array.from({ length: times }, (_, n) => <Fragment key={n}>{content}</Fragment>) : text.repeat(times)
      }
      const href = text ? hrefs?.get(m ? key(m.r0, m.c0) : key(r, c)) : undefined
      if (href) content = <a href={href}>{content}</a>
      else if (hrefs && kind === 0 && content === text && look?.text === undefined) content = withLinks(text, raw, !!whiteSpace, own.color !== undefined || !!color)
      // "Distributed": every line to both edges, a lone word in the middle
      const lone = !!distributed && !/\s/.test(text)
      if (distributed) content = <span style={{ display: 'block', textAlign: lone ? 'center' : 'justify', textAlignLast: lone ? 'center' : 'justify' }}>{content}</span>
      // vertical Justify and Distributed: wrapped lines over the whole height, as in the grid
      if (text && valignSpread && whiteSpace) {
        const line = fontPx(own.fontSize, basePx) * 1.2
        const [high] = wrapHeights([{ text, css: own, width: w - taken - indentOf(rest) - 6 }], base, basePx)
        const tall = m ? l.rowAxis.pos(Math.min(m.r1, lastR) + 1) - l.rowAxis.pos(m.r0) : h
        const pitch = spreadPitch(tall - 1, line, Math.round((high - 1) / line))
        if (pitch !== undefined) content = <span style={{ display: 'block', lineHeight: `${pitch}px`, margin: `${(line - pitch) / 2}px 0` }}>{content}</span>
      }
      // only what differs from the `.de-print-table td` defaults (bottom, pre, left): keeps a big sheet's DOM small
      const style = { ...rest } as CSSProperties
      if (style.background !== undefined) style.background = cssPaint(style.background)
      if (align !== 'left' || rtl) style.textAlign = align as CSSProperties['textAlign']
      const valign = VALIGN[alignItems as string]
      if (valign && valign !== 'bottom') style.verticalAlign = valign
      if (whiteSpace) style.whiteSpace = whiteSpace as CSSProperties['whiteSpace']
      if (color) style.color = cssColor(color)
      if (rtl) style.direction = 'rtl'
      else if (direction) style.direction = 'ltr'
      if (settle) {
        settle(style as Record<string, unknown>, r, c, m)
        const end = m ? Math.min(m.c1, lastC) : c
        // two `<table>`s do not collapse the borders between them: the first row of the next does not say again what the
        // last row above it does (with gridlines they lie over each other there, and the later one's fill over the line)
        if (tables.length && !trs.length && !l.gridLines) {
          let said = true
          for (let i = c; i <= end; i++) said &&= l.colAxis.size(i) === 0 || under[i]
          if (said) style.borderTop = 'none'
        }
        const line = style.borderBottom !== undefined && style.borderBottom !== 'none'
        for (let i = c; i <= end; i++) under[i] = line
      }
      const decor = look && (look.bar || look.icon) ? condDecor(look, l.rowAxis.size(r), align, alignItems as string | undefined, t) : undefined
      if (decor) style.position = 'relative'
      if (taken) style.paddingLeft = taken + 2
      const spark = sparks.rows.get(m?.r0 ?? r)?.get(m?.c0 ?? c)
      if (spark) style.position = 'relative'
      tds.push(
        <td
          key={c}
          style={style}
          data-de-fit={text && (!spill || over !== undefined) ? (kind === 1 ? '#' : inRuns ? 'runs' : '') : undefined}
          data-de-over={text && over ? over : undefined}
          colSpan={m ? visibleIn(l.colAxis, m.c0, Math.min(m.c1, lastC)) : undefined}
          rowSpan={m ? visibleIn(l.rowAxis, m.r0, Math.min(m.r1, lastR)) : undefined}
        >
          {decor}
          {spark && sparklineEl(spark, sparks, { left: 0, top: 0, width: Math.max(1, w - 1), height: Math.max(1, (m ? l.rowAxis.pos(Math.min(m.r1, lastR) + 1) - l.rowAxis.pos(m.r0) : h) - 1) }, t)}
          {(decor || spark) && text ? <span style={{ position: 'relative' }}>{content}</span> : content}
        </td>,
      )
    })
    trs.push(
      <tr key={r} style={{ height: h }}>
        {tds}
      </tr>,
    )
  }
  if (trs.length || !tables.length) tables.push(trs)

  const width = cols.reduce((w, c) => w + l.colAxis.size(c), 0)
  const landscape = width > PORTRAIT_W
  const fit = Math.max(0.35, Math.min(1, (landscape ? LANDSCAPE_W : PORTRAIT_W) / Math.max(1, width)))
  const className = l.gridLines ? 'de-print-table de-print-grid' : 'de-print-table'
  const tableStyle = { width, ...(meta.baseFont as CSSProperties) }
  const colgroup = (
    <colgroup>
      {cols.map((c) => (
        <col key={c} style={{ width: l.colAxis.size(c) }} />
      ))}
    </colgroup>
  )
  const node = (
    <div className="de-print-sheet de-print-fit" style={{ '--de-fit': fit } as CSSProperties}>
      {tables.map((rows, i) => (
        <table key={i} className={className} style={tableStyle}>
          {colgroup}
          <tbody>{rows}</tbody>
        </table>
      ))}
    </div>
  )
  return {
    node,
    size: landscape ? 'landscape' : 'auto',
    margin: '12mm',
    notice: l.rows > MAX_PRINT_ROWS ? t.xlsx.printOnlyFirst(MAX_PRINT_ROWS, t.locale) : undefined,
  }
}
