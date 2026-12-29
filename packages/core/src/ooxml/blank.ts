/** Metadata and locale for new Office files. */
import type { DocProps } from './properties'
export interface NewFileOptions {
  /** the paper of a new text document. Default: the one of the `language`'s country (Letter in the US, Canada, Mexico and some others, else A4) */
  paper?: 'a4' | 'letter'
  /** BCP 47 tag of the language its text is in, for spell checking ("de-DE"). Defaults to en-US. */
  language?: string
  /** who made it. */
  author?: string
}

/** a tag as Office writes one, language and country ("de" → de-DE), and its two parts; null: not a tag */
function language(tag: string | undefined): { tag: string; lang: string; region: string } | null {
  try {
    const own = new Intl.Locale(tag ?? '')
    const { language: lang, region } = own.maximize()
    // (a language nobody knows has no country)
    if (!region) return null
    // (the script where the tag names it, as sr-Latn-RS; that of Chinese is said by the country)
    return { tag: [lang, lang !== 'zh' && own.script, region].filter(Boolean).join('-'), lang, region }
  } catch {
    return null
  }
}

export function fileDefaults(o: NewFileOptions = {}, now = new Date()) {
  const l = language(o.language) ?? { tag: 'en-US', lang: 'en', region: 'US' }
  const props: DocProps = { creator: o.author, created: now.toISOString().replace(/\.\d+Z$/, 'Z') }
  return { ...l, props }
}
