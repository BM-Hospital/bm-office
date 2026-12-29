import type { Inline } from '../../../../word/src/types'

/**
 * A picture of this document on the clipboard. The page shows it from a `blob:` address, which says nothing of what it
 * is in the document, so the `<img>` carries a key: what a copy or cut of it kept (see `DocxEditor.remember`) is what a
 * paste puts in, the same part of the document with all it has (its SVG, its cut, where it floats).
 */
const tokens = new WeakMap<object, string>()

/** `client`: the document open; a key made for another one is not met in it */
export function pictureKey(client: object, x: Extract<Inline, { t: 'img' }>): string {
  let token = tokens.get(client)
  if (!token) tokens.set(client, (token = Math.random().toString(36).slice(2, 10)))
  return `${token} ${JSON.stringify([x.target, x.rid, x.src, x.w, x.h, x.alt])}`
}
