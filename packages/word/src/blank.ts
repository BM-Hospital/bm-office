import { fileDefaults, type NewFileOptions } from 'bm-office-core/ooxml/blank'
import type { DocProps } from 'bm-office-core/ooxml/properties'
import { escAttr } from 'bm-office-core/xml/raw'

/** what a new document has of its maker */
export interface Fresh {
  /** width and height in twentieths of a point */
  page: [w: number, h: number]
  /** the attributes of its w:lang */
  lang: string
  props: DocProps
}

const PAPER = { a4: [11906, 16838], letter: [12240, 15840] } as const
/** the countries whose paper is Letter (CLDR, `paperSize`) */
const LETTER = new Set(['BZ', 'CA', 'CL', 'CO', 'CR', 'GT', 'MX', 'NI', 'PA', 'PH', 'PR', 'SV', 'US', 'VE'])
/** languages Office keeps beside the one of Latin text, by the attribute it has for them */
const EAST_ASIAN = new Set(['zh', 'ja', 'ko'])
const BIDI = new Set(['ar', 'he', 'fa', 'ur', 'ps', 'sd', 'ug', 'yi', 'dv', 'syr', 'ckb'])

export function wordDefaults(o: NewFileOptions = {}): Fresh {
  const l = fileDefaults(o)
  const beside = EAST_ASIAN.has(l.lang) ? 'eastAsia' : BIDI.has(l.lang) ? 'bidi' : ''
  return {
    page: [...(PAPER[o.paper as keyof typeof PAPER] ?? PAPER[LETTER.has(l.region) ? 'letter' : 'a4'])],
    lang: beside ? `w:val="en-US" w:${beside}="${escAttr(l.tag)}"` : `w:val="${escAttr(l.tag)}"`,
    props: l.props,
  }
}
