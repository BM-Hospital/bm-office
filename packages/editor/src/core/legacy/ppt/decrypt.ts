/**
 * A PowerPoint presentation with a password to open ([MS-PPT] 2.3.7, [MS-OFFCRYPTO] 2.3.5): each object of the persist
 * directory is encrypted by itself, and so is each picture. They are decrypted before the presentation is read, so
 * the reader sees one without a password.
 */
import { openRc4, type Rc4Encryption } from '../../crypto/cryptoapi'
import { PASSWORD_MESSAGE } from '../../../../../core/src/ooxml/filetype'
import type { Cfb } from '../cfb'
import { MAX_EDITS, storageOf } from './document'
import { BLIP_FIRST, BLIP_LAST } from './escher'
import { Rec, RT } from './records'

const ENCRYPTED_TOKEN = 0xf3d1c4df

/**
 * Puts the streams decrypted in place of the encrypted ones; a presentation that is not encrypted stays as it is.
 * True when it took the password given. Fails as `openRc4` does.
 */
export function decryptPpt(cfb: Cfb, password: string | undefined): boolean {
  const base = storageOf(cfb)
  const doc = cfb.stream(base + 'PowerPoint Document')
  const cu = cfb.stream(base + 'Current User')
  const user = cu && Rec.at(cu, 0)
  if (!doc) return false

  // the objects of every save, by offset: the older versions are encrypted too, each with the id it shares with the newer
  const edits: Rec[] = []
  const objects = new Map<number, number>()
  let cryptRef = 0
  let crypt: Rec | undefined
  const seen = new Set<number>()
  for (let off = user?.u32(8) ?? 0; off && !seen.has(off) && edits.length < MAX_EDITS; ) {
    seen.add(off)
    const edit = Rec.at(doc, off)
    if (edit?.type !== RT.UserEditAtom) break
    if (!edits.length && edit.len >= 32) cryptRef = edit.u32(28)
    edits.push(edit)
    const dir = Rec.at(doc, edit.u32(12))
    if (dir?.type === RT.PersistDirectoryAtom && !seen.has(dir.start)) {
      seen.add(dir.start)
      for (let k = 0; k + 4 <= dir.len; ) {
        const v = dir.u32(k)
        k += 4
        for (let i = 0; i < v >>> 20 && k + 4 <= dir.len; i++, k += 4) {
          const id = (v & 0xfffff) + i
          if (id !== cryptRef) objects.set(dir.u32(k), id)
          else crypt ??= Rec.at(doc, dir.u32(k))
        }
      }
    }
    off = edit.u32(8)
  }
  // (some files are encrypted although their Current User stream says that they are not)
  if (crypt?.type !== RT.CryptSession10Container) {
    if (user?.u32(4) === ENCRYPTED_TOKEN || cfb.has('EncryptedSummary')) throw new Error(PASSWORD_MESSAGE)
    return false
  }
  const rc4 = openRc4(doc.slice(crypt.start, crypt.end), password)

  // one key stream over an object's header and body. Objects do not overlap: one that does is a damaged file's
  let end = 0
  for (const [off, id] of [...objects].sort((a, b) => a[0] - b[0])) {
    if (off < end || off + 8 > doc.length) continue
    const cipher = rc4.block(id)
    cipher.apply(doc.subarray(off, off + 8))
    end = Rec.at(doc, off)!.end
    cipher.apply(doc.subarray(off + 8, end))
  }
  // the edits refer to no encryption any more
  for (const e of edits) if (e.len >= 32) doc.fill(0, e.start + 28, e.start + 32)
  cfb.replace(base + 'PowerPoint Document', doc)
  const pictures = cfb.stream(base + 'Pictures')
  if (pictures) {
    decryptPictures(pictures, rc4)
    cfb.replace(base + 'Pictures', pictures)
  }
  return rc4.byPassword
}

/** The fields of each picture (OfficeArtBlip) are encrypted one by one, each from the start of the key stream of block 0. */
function decryptPictures(data: Uint8Array, rc4: Rc4Encryption) {
  for (let at = 0; at + 8 <= data.length; ) {
    rc4.block(0).apply(data.subarray(at, at + 8))
    const r = Rec.at(data, at)!
    // not a picture: the ones from here on are left out, the slides still open
    if (r.type < BLIP_FIRST || r.type > BLIP_LAST) return
    // one or two ids, then a tag, or the header of a metafile
    const fields = [16, ...(r.inst & 1 ? [16] : []), r.type <= 0xf01c ? 34 : 1, r.len]
    at += 8
    for (const n of fields) {
      const next = Math.min(at + n, r.end)
      if (next > at) rc4.block(0).apply(data.subarray(at, next))
      at = next
    }
  }
}
