/**
 * A picture whose bytes are not in the document (`Inline` `img` with `away`): one a Markdown file names by an address.
 * Nothing is fetched. The view shows a box with these words; a file or a clipboard other programs read has words.
 */
import { safeHref } from '../utils/url'

// The address and the alt of such a picture may come from anyone (a web page pasted, a peer of a room, a file): what
// enters the document goes through these.

/** no control characters, line breaks, `<` or `>`: they are percent-encoded (no address holds them as they are) */
export const cleanAddress = (at: string): string =>
  at.replace(/\p{Surrogate}/gu, '\uFFFD').replace(/[<>\u0000-\u001f\u007f-\u009f\u2028\u2029\ufffe\uffff]/g, (c) => encodeURIComponent(c))

/** one line: a run of white space and control characters that is more than spaces is one space */
export const cleanAlt = (alt: string): string => alt.replace(/\p{Surrogate}/gu, '\uFFFD').replace(/[\s\u0000-\u001f\u007f-\u009f\ufffe\uffff]+/g, (run) => (/^ +$/.test(run) ? run : ' '))

/** whether an address is of a scheme no picture has: a script, a file of this machine, data that is no image */
export function refusedAddress(at: string): boolean {
  // (as a browser reads a scheme: white space and control characters in and before it do not count)
  const plain = at.replace(/[\u0000-\u0020]+/g, '')
  return /^(javascript|vbscript|file):/i.test(plain) || (/^data:/i.test(plain) && !/^data:image\//i.test(plain))
}

/** the picture an address and an alt from outside make, if they may make one */
export function outsidePicture(at: string | null | undefined, alt: string | null | undefined): { away: string; alt?: string } | null {
  if (!at || refusedAddress(at)) return null
  const clean = cleanAlt(alt ?? '')
  return { away: cleanAddress(at), ...(clean ? { alt: clean } : {}) }
}

/** what stands for it in a document or a text that other programs read */
export const awayWords = (x: { alt?: string; away: string }): string => (x.alt?.trim() ? x.alt : x.away)

/** what its box says: the alt text, else the name of its file */
export function awayLabel(x: { alt?: string; away: string }): string {
  if (x.alt?.trim()) return x.alt
  if (/^data:/i.test(x.away)) return 'picture'
  const path = x.away.split(/[?#]/, 1)[0].replace(/\/+$/, '')
  return path.slice(path.lastIndexOf('/') + 1) || x.away
}

/** its address as a link, when it is one of the web */
export const webAddress = (at: string): string | undefined => (/^(https?:)?\/\//i.test(at) ? safeHref(at) : undefined)
