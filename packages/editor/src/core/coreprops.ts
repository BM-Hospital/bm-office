/** What a file says of itself (`docProps/core.xml`), for what is made from it: a PDF's properties, a web page's title. */
import type { OpcPackage } from '../../../core/src/archive/opc'
import { cleanLang } from '../../../word/src/structure'
import { kid, parseXml } from '../../../core/src/xml/parser'

export interface CoreProps {
  title?: string
  /** `dc:creator` */
  author?: string
  subject?: string
  keywords?: string
  /** `dc:language`, when it is a language tag */
  lang?: string
}

/** a text of one line, of a length a window's title or a PDF's property can take */
const line = (s: string | undefined) => s?.replace(/[\u0000-\u001f\u007f-\u009f\ufffe\uffff]+/g, ' ').trim().slice(0, 2000) || undefined

/** the properties of a package; none of one that has no such part, or a damaged one */
export async function coreProps(pkg: OpcPackage): Promise<CoreProps> {
  const path = 'docProps/core.xml'
  if (!pkg.has(path)) return {}
  try {
    const root = parseXml(await pkg.text(path))
    const of = (name: string) => line(kid(root, name)?.t)
    const out: CoreProps = { title: of('title'), author: of('creator'), subject: of('subject'), keywords: of('keywords'), lang: cleanLang(of('language')) }
    return Object.fromEntries(Object.entries(out).filter(([, v]) => v))
  } catch {
    return {}
  }
}
