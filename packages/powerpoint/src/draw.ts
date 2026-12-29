import type { FontBook } from 'bm-office-core/font/book'
import { multiply, rectPath, scale, translate } from 'bm-office-core/draw/path'
import { layoutParagraphs, type ParaSpec, type RunStyle } from 'bm-office-core/draw/text'
import type { DrawItem, Page } from 'bm-office-core/draw/types'
import type { SlideModel } from 'bm-office-core/drawingml/types'

import { type SlideDrawOptions, PT, BLACK, WHITE, SlideDrawer, scaled } from 'bm-office-core/drawingml/elements'
/** Lays out one slide as a page. */
export async function slidePage(slide: SlideModel, opts: SlideDrawOptions): Promise<Page> {
  const d = new SlideDrawer(opts)
  const items: DrawItem[] = []
  const all = rectPath(0, 0, slide.w, slide.h)
  // the page is white under a background that lets it through
  items.push({ t: 'path', d: all, fill: { t: 'color', color: WHITE } })
  if (slide.bg) items.push(...(await d.fill(slide.bg, all, { x: 0, y: 0, w: slide.w, h: slide.h })))
  for (const el of slide.els) if (!(el.t === 'shape' && el.unseen)) items.push(...(await d.element(el)))
  return { w: slide.w, h: slide.h, items: [{ t: 'group', clip: all, items }], ...(slide.title ? { title: slide.title } : {}) }
}

export interface NotesPageOptions {
  fonts: FontBook
  /** the page's size, px (default 720 × 960) */
  w?: number
  h?: number
  /** the font of the notes (default Calibri, as the slides') */
  defaultFont?: string
  onWarning?: (text: string) => void
}

/**
 * A notes page, as PowerPoint prints one: the slide's page made smaller at the top, framed, and the slide's notes under
 * it in 12 pt.
 */
export async function notesPage(slide: Page, notes: string | undefined, opts: NotesPageOptions): Promise<Page> {
  const W = opts.w ?? 720
  const H = opts.h ?? 960
  // the places of PowerPoint's own notes master: the slide in the top third, the notes below it
  const img = { x: W * 0.1, y: H * 0.075, w: W * 0.8, h: H * 0.375 }
  const body = { x: W * 0.1, y: H * 0.475, w: W * 0.8, h: H * 0.45 }
  const k = Math.min(img.w / slide.w, img.h / slide.h)
  const sw = slide.w * k
  const sh = slide.h * k
  const sx = img.x + (img.w - sw) / 2
  const sy = img.y + (img.h - sh) / 2
  const items: DrawItem[] = [
    { t: 'path', d: rectPath(0, 0, W, H), fill: { t: 'color', color: WHITE } },
    // (links of the slide are left out: they would lead off a picture of it)
    { t: 'group', transform: multiply(scale(k), translate(sx, sy)), clip: rectPath(0, 0, slide.w, slide.h), items: withoutLinks(slide.items) },
    { t: 'path', d: rectPath(sx, sy, sw, sh), stroke: { paint: { t: 'color', color: BLACK }, width: 0.75 } },
  ]
  if (notes?.trim()) {
    const font = opts.defaultFont ?? '"Calibri", Carlito, sans-serif'
    const missed = new Set<string>()
    const style: RunStyle = { font, size: 12 * PT, color: BLACK }
    const paras: ParaSpec[] = notes.split(/\r\n|\r|\n/).map((line) => ({ runs: [{ text: line, style }], align: 'left', marL: 0, indent: 0, before: 0, after: 0, emptySize: 12 * PT }))
    const lay = (k: number) =>
      layoutParagraphs(opts.fonts, paras.map((p) => scaled(p, k, 0)), body.w, {
        onMissing: (f) => {
          const name = f.replace(/^"([^"]*)".*$/, '$1').split(',')[0].trim()
          if (!missed.has(name)) missed.add(name), opts.onWarning?.(`No font file for ${name}: its text is set in Helvetica`)
        },
      })
    // notes longer than their place are made smaller until they fit (down to an eighth: past it, they are cut off)
    let out = await lay(1)
    if (out.height > body.h) {
      let lo = 1 / 8
      let hi = 1
      out = await lay(lo)
      if (out.height <= body.h) {
        for (let k = 0; k < 8; k++) {
          const mid = (lo + hi) / 2
          const o = await lay(mid)
          if (o.height <= body.h) (out = o), (lo = mid)
          else hi = mid
        }
      }
    }
    items.push({ t: 'group', transform: translate(body.x, body.y), ...(out.height > body.h ? { clip: rectPath(0, 0, body.w, body.h) } : {}), items: out.items })
  }
  return { w: W, h: H, items, ...(slide.title ? { title: slide.title } : {}) }
}

function withoutLinks(items: DrawItem[]): DrawItem[] {
  const out: DrawItem[] = []
  for (const it of items) {
    if (it.t === 'link') continue
    out.push(it.t === 'group' ? { ...it, items: withoutLinks(it.items) } : it)
  }
  return out
}
