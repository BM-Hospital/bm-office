/**
 * The icons of the icon sets of conditional formats, as shapes in a 16 × 16 box: the grid draws them as SVG, the
 * printed page as paths. Drawn here; they say what Excel's say (an arrow's direction, a light's color), not how its
 * artwork looks.
 */
import { dict } from 'bm-office-core/utils/dict'

export interface IconShape {
  d: string
  fill: string
  stroke?: string
}

const RED = '#d64541'
const YELLOW = '#e8a317'
const GREEN = '#3c9a5f'
const PINK = '#ee9a94'
const GRAY = '#8a8f96'
const DARK = '#3b3f45'
const PALE = '#d9dce0'
const BLUE = '#3a78c2'

const circle = (cx: number, cy: number, r: number) => `M${cx - r} ${cy}a${r} ${r} 0 1 0 ${2 * r} 0a${r} ${r} 0 1 0 ${-2 * r} 0z`
const rect = (x: number, y: number, w: number, h: number) => `M${x} ${y}h${w}v${h}h${-w}z`

/** an arrow pointing up, turned `quarter * 45` degrees clockwise (written out: a path has no transform) */
const UP: [number, number][] = [[8, 1], [14.5, 8], [10.5, 8], [10.5, 15], [5.5, 15], [5.5, 8], [1.5, 8]]
function arrow(eighth: number, fill: string): IconShape[] {
  const a = (eighth * Math.PI) / 4
  const [sin, cos] = [Math.sin(a), Math.cos(a)]
  const at = ([x, y]: [number, number]) => `${+(8 + (x - 8) * cos - (y - 8) * sin).toFixed(2)} ${+(8 + (x - 8) * sin + (y - 8) * cos).toFixed(2)}`
  return [{ d: `M${UP.map(at).join('L')}z`, fill, stroke: DARK }]
}
const UP8 = 0
const UP_RIGHT = 1
const RIGHT = 2
const DOWN_RIGHT = 3
const DOWN = 4

const light = (fill: string): IconShape[] => [{ d: circle(8, 8, 6.5), fill, stroke: DARK }]
const rimmed = (fill: string): IconShape[] => [{ d: 'M3 1h10q2 0 2 2v10q0 2-2 2H3q-2 0-2-2V3q0-2 2-2z', fill: DARK }, { d: circle(8, 8, 5), fill }]
const flag = (fill: string): IconShape[] => [{ d: rect(2, 1, 1.6, 14), fill: DARK }, { d: 'M3.6 2q3-1.5 5.4 0t5 0v7q-2.6 1.5-5 0t-5.4 0z', fill, stroke: DARK }]

const CHECK = 'M3.5 8.2l1.6-1.6 2 2 4-4.2 1.6 1.6-5.6 5.8z'
const CROSS = 'M4.4 3L8 6.6 11.6 3 13 4.4 9.4 8 13 11.6 11.6 13 8 9.4 4.4 13 3 11.6 6.6 8 3 4.4z'
const BANG = rect(6.8, 3, 2.4, 6.5) + circle(8, 12, 1.4)
const circled = (mark: string, fill: string): IconShape[] => [{ d: circle(8, 8, 7.5), fill }, { d: mark, fill: '#ffffff' }]
const plain = (mark: string, fill: string): IconShape[] => [{ d: mark, fill, stroke: DARK }]

/** four bars of a signal, `n` of them filled */
const bars = (n: number): IconShape[] => [0, 1, 2, 3].map((i) => ({ d: rect(1 + i * 3.7, 11 - i * 3.3, 2.8, 4 + i * 3.3), fill: i < n ? BLUE : PALE, stroke: GRAY }))
/** a disc with `n` quarters filled, from the top, clockwise */
const QUARTERS = ['', 'M8 8V1.5A6.5 6.5 0 0 1 14.5 8z', 'M8 8V1.5a6.5 6.5 0 0 1 0 13z', 'M8 8V1.5A6.5 6.5 0 1 1 1.5 8z', circle(8, 8, 6.5)]
const quarter = (n: number): IconShape[] => [{ d: circle(8, 8, 6.5), fill: PALE, stroke: DARK }, ...(n ? [{ d: QUARTERS[n], fill: DARK }] : [])]
/** a square of four, `n` of them filled */
const BOXES: [number, number][] = [[2, 8.5], [8.5, 8.5], [2, 2], [8.5, 2]]
const boxes = (n: number): IconShape[] => BOXES.map(([x, y], i) => ({ d: rect(x, y, 5.5, 5.5), fill: i < n ? BLUE : PALE, stroke: GRAY }))

const STAR = 'M8 1l2.1 4.5 4.9.6-3.6 3.4.9 4.9L8 12l-4.3 2.4.9-4.9L1 6.1l4.9-.6z'
const HALF_STAR = 'M8 1v11l-4.3 2.4.9-4.9L1 6.1l4.9-.6z'
const star = (n: number): IconShape[] => [
  { d: STAR, fill: n === 2 ? YELLOW : PALE, stroke: '#9a6c0a' },
  ...(n === 1 ? [{ d: HALF_STAR, fill: YELLOW }] : []),
]

/** by set: its icons, the one of the lowest values first */
export const ICON_SETS: Record<string, IconShape[][]> = dict({
  '3Arrows': [arrow(DOWN, RED), arrow(RIGHT, YELLOW), arrow(UP8, GREEN)],
  '3ArrowsGray': [arrow(DOWN, GRAY), arrow(RIGHT, GRAY), arrow(UP8, GRAY)],
  '3Flags': [flag(RED), flag(YELLOW), flag(GREEN)],
  '3TrafficLights1': [light(RED), light(YELLOW), light(GREEN)],
  '3TrafficLights2': [rimmed(RED), rimmed(YELLOW), rimmed(GREEN)],
  '3Signs': [plain('M8 1l7 7-7 7-7-7z', RED), plain('M8 1.5L15.5 14.5H.5z', YELLOW), light(GREEN)],
  '3Symbols': [circled(CROSS, RED), circled(BANG, YELLOW), circled(CHECK, GREEN)],
  '3Symbols2': [plain(CROSS, RED), plain(BANG, YELLOW), plain(CHECK, GREEN)],
  '3Triangles': [plain('M2 4h12l-6 9z', RED), plain(rect(2, 6.5, 12, 3), YELLOW), plain('M8 3l6 9H2z', GREEN)],
  '3Stars': [star(0), star(1), star(2)],
  '4Arrows': [arrow(DOWN, RED), arrow(DOWN_RIGHT, YELLOW), arrow(UP_RIGHT, YELLOW), arrow(UP8, GREEN)],
  '4ArrowsGray': [arrow(DOWN, GRAY), arrow(DOWN_RIGHT, GRAY), arrow(UP_RIGHT, GRAY), arrow(UP8, GRAY)],
  '4RedToBlack': [light(DARK), light(GRAY), light(PINK), light(RED)],
  '4Rating': [bars(1), bars(2), bars(3), bars(4)],
  '4TrafficLights': [light(DARK), light(RED), light(YELLOW), light(GREEN)],
  '5Arrows': [arrow(DOWN, RED), arrow(DOWN_RIGHT, YELLOW), arrow(RIGHT, YELLOW), arrow(UP_RIGHT, YELLOW), arrow(UP8, GREEN)],
  '5ArrowsGray': [arrow(DOWN, GRAY), arrow(DOWN_RIGHT, GRAY), arrow(RIGHT, GRAY), arrow(UP_RIGHT, GRAY), arrow(UP8, GRAY)],
  '5Rating': [bars(0), bars(1), bars(2), bars(3), bars(4)],
  '5Quarters': [quarter(0), quarter(1), quarter(2), quarter(3), quarter(4)],
  '5Boxes': [boxes(0), boxes(1), boxes(2), boxes(3), boxes(4)],
})

/** the icon as an SVG document */
export const iconSvg = (shapes: IconShape[]) =>
  `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 16 16">${shapes.map((s) => `<path d="${s.d}" fill="${s.fill}"${s.stroke ? ` stroke="${s.stroke}" stroke-width="0.8"` : ''}/>`).join('')}</svg>`
