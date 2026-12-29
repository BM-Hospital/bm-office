import { openPackage, type Input } from '../../../../../core/src/archive/open'
import { safeHref } from '../../../../../core/src/utils/url'
import { DocxDocument } from '../../../../../word/src/parser'
import { readDocx } from '../../../../../word/src/layout/index'
import type { Block, Inline, Paragraph, RunStyle, Table } from '../../../../../word/src/types'

const twips = (pt: number) => Math.round(pt * 20)
const hex = Array.from({ length: 256 }, (_, b) => b.toString(16).padStart(2, '0'))

// RTF's \u expects signed UTF-16 units, including both halves of a surrogate pair.
function escapeText(s: string) {
  return s.replace(/\r\n|[\\{}\x00-\x1f\x7f-\uffff]/g, (ch) => {
    if (ch === '\\' || ch === '{' || ch === '}') return '\\' + ch
    if (ch === '\t') return '\\tab '
    if (ch === '\n' || ch === '\r' || ch === '\r\n' || ch === '\v') return '\\line '
    if (ch === '\f') return '\\page '
    const code = ch.charCodeAt(0)
    if (code < 32) return ''
    return '\\u' + (code > 32767 ? code - 65536 : code) + '?'
  })
}

/** Render a saved DOCX snapshot. The document editor can keep working on its own model. */
export async function toRtf(input: Input, warn?: (message: string) => void): Promise<Blob> {
  const { pkg, path } = await openPackage(input, 'docx')
  const doc = await DocxDocument.open(pkg, path)
  const { blocks, meta, notes } = await readDocx(doc)
  const fonts = new Map<string, number>()
  const colors = new Map<string, number>()
  const parts: BlobPart[] = []
  const activeNotes = new Set<string>()
  let simplified = pkg.has('word/comments.xml')
  const push = (s: string) => {
    parts.push(s)
  }
  function font(css?: string) {
    const name =
      (css || meta.font || 'Times New Roman')
        .split(',')[0]
        .replace(/["';\r\n]/g, '')
        .trim() || 'Times New Roman'
    if (!fonts.has(name)) fonts.set(name, fonts.size)
    return fonts.get(name)!
  }
  font()
  function color(css: string | undefined, word: string) {
    if (!css || !/^#[0-9a-f]{6}$/i.test(css)) return ''
    const key = css.toLowerCase()
    if (!colors.has(key)) colors.set(key, colors.size + 1)
    return '\\' + word + colors.get(key)
  }
  function style(s: RunStyle) {
    let out = '\\f' + font(s.font) + '\\fs' + Math.round(2 * (s.sz ?? meta.sz ?? 11))
    if (s.b) out += '\\b'
    if (s.i) out += '\\i'
    if (s.u && s.u !== 'none') out += s.u === 'double' ? '\\uldb' : '\\ul'
    if (s.strike || s.dstrike) out += '\\strike'
    if (s.caps) out += '\\caps'
    if (s.smallCaps) out += '\\scaps'
    if (s.va) out += s.va === 'sup' ? '\\super' : '\\sub'
    if (s.rtl) out += '\\rtlch'
    if (s.spacing) out += '\\expndtw' + twips(s.spacing)
    return out + color(s.color, 'cf') + color(s.hl ?? s.shd, 'highlight')
  }
  async function picture(run: Extract<Inline, { t: 'img' }>) {
    if (!run.away && pkg.has(run.target)) {
      const bytes = await pkg.zip.bytes(run.target)
      const kind =
        bytes[0] === 137 && bytes[1] === 80 && bytes[2] === 78 && bytes[3] === 71
          ? 'pngblip'
          : bytes[0] === 255 && bytes[1] === 216
            ? 'jpegblip'
            : ''
      if (kind) {
        const fl = run.fl
        if (fl) {
          const h = ['margin', 'page', 'column', 'character'].indexOf(fl.hRel)
          const v = ['margin', 'page', 'paragraph', 'line'].indexOf(fl.vRel)
          const prop = (name: string, value: number) => '{\\sp{\\sn ' + name + '}{\\sv ' + value + '}}'
          const wr = fl.wrap === 'none' ? 3 : fl.wrap === 'topAndBottom' ? 1 : 2
          push('{\\shp{\\*\\shpinst\\shpleft' + twips(fl.x) + '\\shptop' + twips(fl.y)
            + '\\shpright' + twips(fl.x + run.w) + '\\shpbottom' + twips(fl.y + run.h)
            + (['\\shpbxmargin', '\\shpbxpage', '\\shpbxcolumn', '\\shpbxignore'][h] ?? '\\shpbxmargin')
            + (['\\shpbymargin', '\\shpbypage', '\\shpbypara', '\\shpbyignore'][v] ?? '\\shpbymargin')
            + '\\shpwr' + wr + '\\shpwrk' + Math.max(0, ['bothSides', 'left', 'right', 'largest'].indexOf(fl.side ?? ''))
            + '\\shpfblwtxt' + (fl.behind ? 1 : 0) + prop('shapeType', 75)
            + prop('posrelh', Math.max(0, h)) + prop('posrelv', Math.max(0, v))
            + prop('posh', 1 + ['left', 'center', 'right', 'inside', 'outside'].indexOf(fl.hAlign ?? ''))
            + prop('posv', 1 + ['top', 'center', 'bottom', 'inside', 'outside'].indexOf(fl.vAlign ?? ''))
            + '{\\sp{\\sn pib}{\\sv ')
        }
        push('{\\pict\\' + kind + '\\picwgoal' + twips(run.w) + '\\pichgoal' + twips(run.h) + '\n')
        for (let i = 0; i < bytes.length; i += 8192) {
          push(Array.from(bytes.subarray(i, i + 8192), (b) => hex[b]).join('') + '\n')
        }
        push('}')
        if (fl) push('}}}}')
        return
      }
    }
    simplified = true
    push(escapeText(run.alt || '[Image]'))
  }
  async function paragraph(p: Paragraph, inTable: number) {
    const s = p.ps
    let start = '\\pard\\plain' + (inTable ? '\\intbl\\itap' + inTable : '')
    if (p.pb || s.pageBreakBefore) start += '\\pagebb'
    if (s.bidi) start += '\\rtlpar'
    if (s.keepNext) start += '\\keepn'
    if (s.keepLines) start += '\\keep'
    if (s.align) start += '\\' + { left: 'ql', right: 'qr', center: 'qc', justify: 'qj', distribute: 'qj' }[s.align]
    if (s.indL) start += '\\li' + twips(s.indL)
    if (s.indR) start += '\\ri' + twips(s.indR)
    if (s.indFirst) start += '\\fi' + twips(s.indFirst)
    if (s.before) start += '\\sb' + twips(s.before)
    if (s.after) start += '\\sa' + twips(s.after)
    if (s.line)
      start +=
        s.lineRule === 'auto'
          ? '\\sl' + Math.round(s.line * 240) + '\\slmult1'
          : '\\sl' + twips(s.line) * (s.lineRule === 'exact' ? -1 : 1) + '\\slmult0'
    for (const tab of s.tabs ?? [])
      if (tab.a !== 'clear')
        start += { left: '', right: '\\tqr', center: '\\tqc', decimal: '\\tqdec' }[tab.a] + '\\tx' + twips(tab.pos)
    push(start + ' ')
    if (p.marker) {
      simplified = true
      push('{' + style(p.marker.s) + ' ' + escapeText(p.marker.text) + '}' + (p.marker.tab ? '\\tab ' : ' '))
    }
    for (const run of p.runs) {
      if (run.tc) simplified = true
      if (run.tc?.k === 'del' || ('hidden' in run && run.hidden)) continue
      if (run.t === 'img') {
        await picture(run)
        continue
      }
      if (run.t === 'box') {
        simplified = true
        push('{')
        await writeBlocks(run.blocks, inTable)
        push('}')
        continue
      }
      if (run.t === 'shape') {
        simplified = true
        push(escapeText(run.label || run.alt || '[Drawing]'))
        continue
      }
      if (run.s.vanish) continue
      if (run.t === 'ref' && run.note) {
        const [kind, id] = run.note
        const body = notes[kind].get(id)
        if (body && !activeNotes.has(kind + id) && activeNotes.size < 8) {
          activeNotes.add(kind + id)
          push('{\\super\\chftn}{\\footnote' + (kind === 'end' ? '\\ftnalt' : '') + '\\chftn ')
          await writeBlocks(body, 0)
          push('}')
          activeNotes.delete(kind + id)
          continue
        }
      }
      if (run.t === 'ref' && run.eq) simplified = true
      const text = run.t === 'field' ? (run.result ?? '1') : run.text
      const formatted = '{' + style(run.s) + ' ' + escapeText(text) + '}'
      const url = run.t === 'text' ? safeHref(run.href) : undefined
      if (url && /^(https?:\/\/|mailto:)/i.test(url) && !/[\\{}"\x00-\x1f]/.test(url))
        push('{\\field{\\*\\fldinst HYPERLINK "' + escapeText(url) + '"}{\\fldrslt ' + formatted + '}}')
      else if (run.t === 'field')
        push('{\\field{\\*\\fldinst ' + (run.kind === 'PAGE' ? 'PAGE' : 'NUMPAGES') + '}{\\fldrslt ' + formatted + '}}')
      else push(formatted)
    }
  }
  async function table(t: Table, depth: number) {
    const nested = depth > 1
    for (const row of t.rows) {
      if (row.del || !row.cells.length) continue
      let def = '\\trowd\\trgaph108'
      if (row.h) def += '\\trrh' + twips(row.exact ? -row.h : row.h)
      {
        let x = 0,
          col = row.before ?? 0
        for (const cell of row.cells) {
          const n = Math.max(1, cell.colSpan)
          if (cell.rowSpan > 1) simplified = true
          const width = t.cols.slice(col, col + n).reduce((a, b) => a + b, 0) || cell.w || 72
          col += n
          x += Math.max(1, twips(width))
          for (const side of ['t', 'l', 'b', 'r'] as const) {
            const border = cell.borders?.[side]
            if (!border || border === 'none') continue
            const width = parseFloat(border) || 0.5
            def += '\\clbrdr' + side + '\\brdrs\\brdrw' + Math.max(1, twips(width))
            def += color(border.match(/#[0-9a-f]{6}/i)?.[0], 'brdrcf')
          }
          def += color(cell.shd, 'clcbpat') + '\\cellx' + x
        }
      }
      if (!nested) push(def)
      for (const cell of row.cells) {
        await writeBlocks(cell.blocks, depth)
        if (cell.blocks.at(-1)?.t !== 'p') push('\\pard\\intbl\\itap' + depth + ' ')
        push(nested ? '\\nestcell ' : '\\cell ')
      }
      push(nested ? '{\\*\\nesttableprops' + def + '\\nestrow}\n' : '\\row\n')
    }
  }
  async function writeBlocks(items: Block[], inTable: number) {
    for (let i = 0; i < items.length; i++) {
      const item = items[i]
      if (item.t === 'p') {
        if (item.gone) continue
        await paragraph(item, inTable)
        if (!inTable || i < items.length - 1) push('\\par\n')
      } else if (item.t === 'tbl') await table(item, inTable + 1)
      else {
        simplified = true
        push('\\sect\n')
      }
    }
  }
  const p = meta.page
  push(
    '\\paperw' +
      twips(p.w) +
      '\\paperh' +
      twips(p.h) +
      '\\margl' +
      twips(p.ml) +
      '\\margr' +
      twips(p.mr) +
      '\\margt' +
      twips(p.mt) +
      '\\margb' +
      twips(p.mb) +
      '\\headery' +
      twips(p.header) +
      '\\footery' +
      twips(p.footer),
  )
  if (meta.titlePg) push('\\titlepg')
  if (meta.evenOdd) push('\\facingp')
  for (const [dest, body] of [
    ['header', meta.header],
    ['footer', meta.footer],
    ['headerf', meta.firstHeader],
    ['footerf', meta.firstFooter],
    ['headerl', meta.evenHeader],
    ['footerl', meta.evenFooter],
  ] as const) {
    if (body?.length) {
      push('{\\' + dest + ' ')
      await writeBlocks(body, 0)
      push('}')
    }
  }
  await writeBlocks(blocks, 0)
  const fontTable = Array.from(fonts, ([name, id]) => '{\\f' + id + '\\fnil ' + escapeText(name) + ';}').join('')
  const colorTable = Array.from(
    colors.keys(),
    (c) =>
      '\\red' +
      parseInt(c.slice(1, 3), 16) +
      '\\green' +
      parseInt(c.slice(3, 5), 16) +
      '\\blue' +
      parseInt(c.slice(5), 16) +
      ';',
  ).join('')
  const header = '{\\rtf1\\ansi\\ansicpg1252\\deff0\\uc1{\\fonttbl' + fontTable + '}{\\colortbl;' + colorTable + '}\n'
  if (simplified) warn?.('RTF simplifies some document features. Download a Word copy to keep the editable structure.')
  return new Blob([header, ...parts, '}'], { type: 'application/rtf' })
}
