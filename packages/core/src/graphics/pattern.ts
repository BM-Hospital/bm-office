/** DrawingML's preset pattern fills, for every painter of them: charts, slides on screen and in PDF. */
import { dict } from '../utils/dict'

/**
 * DrawingML's preset patterns as Office draws them: 8 × 8 bitmaps (the Windows hatch bitmaps), a row per byte, its high
 * bit at the left. Charts draw a cell as a point,
 * slides as a pixel. PDF pages, where the cells are too fine to draw, mix the two colors (`patternCover`).
 */
const PATTERNS: Record<string, string> = dict({
  pct5: '8000000008000000', pct10: '8000080080000800', pct20: '8800220088002200', pct25: '8822882288228822',
  pct30: 'aa44aa11aa44aa11', pct40: 'aa55aa51aa55aa15', pct50: 'aa55aa55aa55aa55', pct60: 'ee55bb55ee55bb55',
  pct70: '77dd77dd77dd77dd', pct75: '77ffddff77ffddff', pct80: 'effffeffeffffeff', pct90: 'fffffff7ffffff7f',
  horz: 'ff00000000000000', vert: '8080808080808080', ltHorz: 'ff000000ff000000', ltVert: '8888888888888888',
  dkHorz: 'ffff0000ffff0000', dkVert: 'cccccccccccccccc', narHorz: 'ff00ff00ff00ff00', narVert: '5555555555555555',
  dashHorz: 'f00000000f000000', dashVert: '8080808008080808', cross: 'ff80808080808080',
  dnDiag: '8040201008040201', upDiag: '0102040810204080', ltDnDiag: '8844221188442211', ltUpDiag: '1122448811224488',
  dkDnDiag: 'cc663399cc663399', dkUpDiag: '3366cc993366cc99', wdDnDiag: 'c1e070381c0e0783', wdUpDiag: '83070e1c3870e0c1',
  dashDnDiag: '0000884422110000', dashUpDiag: '0000112244880000', diagCross: '8142241818244281',
  smCheck: '9966669999666699', lgCheck: 'f0f0f0f00f0f0f0f', smGrid: 'ff888888ff888888', lgGrid: 'ff80808080808080',
  dotGrid: 'aa00800080008000', smConfetti: '8008400210012004', lgConfetti: 'b130031bd8c00c8d', horzBrick: 'ff808080ff080808',
  diagBrick: '0102040818244281', solidDmnd: '10387cfe7c381000', openDmnd: '8244281028448201', dotDmnd: '8000220008002200',
  plaid: 'aa55aa55f0f0f0f0', sphere: '77898f8f7798f8f8', weave: '8854224588142251', divot: '0010081000800180',
  shingle: '038448300c020101', wave: '001825c0001825c0', trellis: 'ff66ff99ff66ff99', zigZag: '8142241881422418',
})

/** a preset pattern's foreground in its 8 × 8 tile, a run of set bits as one rectangle; one not known is drawn at 50 % */
export function patternTile(preset: string, fg: string): string {
  const bits = PATTERNS[preset] ?? PATTERNS.pct50
  let d = ''
  for (let y = 0; y < 8; y++) {
    const row = parseInt(bits.slice(y * 2, y * 2 + 2), 16)
    for (let x = 0; x < 8; ) {
      if (!(row & (0x80 >> x))) {
        x++
        continue
      }
      const from = x
      while (x < 8 && row & (0x80 >> x)) x++
      d += `M${from} ${y}h${x - from}v1h${from - x}z`
    }
  }
  return d ? `<path d="${d}" fill="${fg}"/>` : ''
}

/** how much of a tile the foreground covers, 0-1 */
export function patternCover(preset: string): number {
  const bits = PATTERNS[preset] ?? PATTERNS.pct50
  let n = 0
  for (let i = 0; i < 16; i++) for (let v = parseInt(bits[i], 16); v; v >>= 1) n += v & 1
  return n / 64
}

/** one tile as an SVG picture of its own (8 × 8), for a CSS background; the colors must be checked ones (`cssColor`) */
export function patternSvg(preset: string, fg: string, bg: string): string {
  return `<svg xmlns="http://www.w3.org/2000/svg" width="8" height="8" shape-rendering="crispEdges"><rect width="8" height="8" fill="${bg}"/>${patternTile(preset, fg)}</svg>`
}
