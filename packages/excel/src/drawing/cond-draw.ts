/** A data bar and an icon of conditional formats as drawing commands, for a page: as the grid draws them (`cond.tsx`). */
import { parseColor, rectPath, translate } from 'bm-office-core/draw/path'
import { svgItems } from 'bm-office-core/draw/svg-in'
import type { DrawItem } from 'bm-office-core/draw/types'
import type { FontBook } from 'bm-office-core/font/book'
import { gradient } from 'bm-office-core/drawingml/elements'
import { ICON_SETS, iconSvg } from './cond-icons'
import type { CellCss, CondLook } from '../types'

export const ICON = 16

/** `color` thinned to an eighth over white, where a gradient bar ends */
const faded = (color: string) => `#${[1, 3, 5].map((i) => Math.round(parseInt(color.slice(i, i + 2), 16) / 8 + 255 * (7 / 8)).toString(16).padStart(2, '0')).join('')}`

/** what a look draws in the box of a cell besides its fill and text */
export async function condItems(look: CondLook, css: CellCss, x: number, y: number, w: number, h: number, fonts: FontBook): Promise<DrawItem[]> {
  const out: DrawItem[] = []
  const bar = look.bar
  if (bar) {
    const [left, top, width, height] = [x + 2, y + 2, Math.max(0, w - 4), Math.max(0, h - 4)]
    const bx = left + bar.from * width
    const bw = (bar.to - bar.from) * width
    if (bw > 0 && height > 0) {
      const color = parseColor(bar.color)
      const fade = bar.fade && gradient(`linear-gradient(${bar.fade === 'right' ? 90 : 270}deg, ${bar.color}, ${faded(bar.color)})`, { x: bx, y: top, w: bw, h: height })
      if (fade) out.push({ t: 'path', d: rectPath(bx, top, bw, height), fill: fade })
      else if (color) out.push({ t: 'path', d: rectPath(bx, top, bw, height), fill: { t: 'color', color } })
      const edge = bar.border && parseColor(bar.border)
      if (edge) out.push({ t: 'path', d: rectPath(bx + 0.5, top + 0.5, Math.max(0, bw - 1), height - 1), stroke: { paint: { t: 'color', color: edge }, width: 1 } })
    }
    const axis = bar.axis !== undefined && parseColor(bar.axisColor ?? '#000000')
    if (axis) {
      const ax = left + bar.axis! * width
      out.push({ t: 'path', d: [{ k: 'M', x: ax, y }, { k: 'L', x: ax, y: y + h }], stroke: { paint: { t: 'color', color: axis }, width: 0.75, dash: [2, 2] } })
    }
  }
  const shapes = look.icon && ICON_SETS[look.icon.set]?.[look.icon.i]
  if (shapes) {
    const size = Math.max(6, Math.min(ICON, h - 2))
    const align = look.hide ? css.textAlign : undefined
    const ix = align === 'center' ? x + (w - size) / 2 : align === 'right' ? x + w - size - 2 : x + 2
    const iy = css.alignItems === 'flex-start' ? y + 1 : css.alignItems === 'center' ? y + (h - size) / 2 : y + h - size - 1
    const items = await svgItems(iconSvg(shapes), fonts, { width: size, height: size })
    out.push({ t: 'group', transform: translate(ix, iy), items })
  }
  return out
}
