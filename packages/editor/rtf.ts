export { toRtf } from './src/core/legacy/rtf/write'
import type { Input } from '../core/src/archive/open'
import { open as openDocx } from '../word/index'
import { rtfToDocx } from './src/core/legacy/rtf/index'

/** Convert Rich Text Format to an editable DOCX, preserving the original bytes. */
export async function toDocx(input: Input) {
  const bytes =
    input instanceof Uint8Array ? input : new Uint8Array(input instanceof Blob ? await input.arrayBuffer() : input)
  return rtfToDocx(bytes)
}

export async function open(input: Input) {
  return openDocx(await toDocx(input))
}
