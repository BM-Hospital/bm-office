/**
 * A workbook stream with a password to open ([MS-XLS] 2.2.10): the records after FILEPASS have their data encrypted,
 * not their headers. It is decrypted whole before it is read, so the reader sees a workbook without a password.
 */
import { openRc4 } from '../../crypto/cryptoapi'
import { openXor } from '../../crypto/xor'
import { PASSWORD_MESSAGE } from '../../../../../core/src/ooxml/filetype'
import { R } from './biff'

/** bytes of a block, each encrypted with a key of its own */
const BLOCK = 1024
/** records written as they are: BOF, FILEPASS, UsrExcl, FileLock, InterfaceHdr, RRDInfo, RRDHead */
const PLAIN = new Set<number>([R.BOF, R.FILEPASS, 0x0194, 0x0195, 0x00e1, 0x0196, 0x0138])
/** records that hold pictures: MSODRAWINGGROUP, IMDATA, BKHIM, and CONTINUE, which most often goes on with one */
const PICTURES = new Set<number>([0x00eb, 0x007f, 0x00e9, R.CONTINUE])

const damaged = () => new Error('The file is damaged: the description of its encryption cannot be read')

/** where the FILEPASS record is, among the workbook's global records (write protection may come before it) */
function filePass(dv: DataView): number {
  if (dv.byteLength < 4 || dv.getUint16(0, true) !== R.BOF) return -1
  for (let pos = 0; pos + 4 <= dv.byteLength; pos += 4 + dv.getUint16(pos + 2, true)) {
    const type = dv.getUint16(pos, true)
    if (type === R.FILEPASS) return pos
    if (type === R.EOF) break
  }
  return -1
}

/**
 * The stream decrypted (a copy), or as it is when it is not encrypted. `encrypted`: it took the password given.
 * Fails as `openRc4` and `openXor` do.
 */
export function decryptXls(stream: Uint8Array, password: string | undefined): { stream: Uint8Array; encrypted: boolean } {
  const dv = new DataView(stream.buffer, stream.byteOffset, stream.byteLength)
  const at = filePass(dv)
  if (at < 0) return { stream, encrypted: false }
  const length = at + 4 <= stream.length ? dv.getUint16(at + 2, true) : 0
  const end = at + 4 + length
  if (length < 4 || end > stream.length) throw damaged()
  const out = stream.slice()
  // wEncryptionType 1 is RC4; 0 is XOR, as are the 4 bytes of a BIFF5 record, which has no type
  const type = length === 4 ? 0 : dv.getUint16(at + 4, true)
  if (type === 0) {
    const key = at + (length === 4 ? 4 : 6)
    if (key + 4 > end) throw damaged()
    const { bytes, byPassword } = openXor(dv.getUint16(key, true), dv.getUint16(key + 2, true), password)
    decryptXor(out, end, bytes)
    return { stream: out, encrypted: byPassword }
  }
  if (type !== 1) throw new Error(PASSWORD_MESSAGE)
  const rc4 = openRc4(stream.subarray(at + 6, end), password)

  let block = -1
  let cipher = rc4.block(0)
  let used = 0
  // positions count from the start of the stream, headers and all: what is not encrypted takes its key bytes too
  const decrypt = (from: number, to: number) => {
    while (from < to) {
      const n = Math.floor(from / BLOCK)
      if (n !== block) {
        block = n
        cipher = rc4.block(n)
        used = 0
      }
      cipher.apply(new Uint8Array(from - n * BLOCK - used))
      const stop = Math.min(to, (n + 1) * BLOCK)
      cipher.apply(out.subarray(from, stop))
      used = stop - n * BLOCK
      from = stop
    }
  }
  eachEncrypted(out, end, decrypt)
  return { stream: out, encrypted: rc4.byPassword }
}

/** calls `f` with the start and end of the encrypted data of each record from `pos` on, the record's length and its type */
function eachEncrypted(stream: Uint8Array, pos: number, f: (from: number, to: number, length: number, type: number) => void) {
  const dv = new DataView(stream.buffer, stream.byteOffset, stream.byteLength)
  while (pos + 4 <= stream.length) {
    const type = dv.getUint16(pos, true)
    const length = dv.getUint16(pos + 2, true)
    // a sheet's place in the stream (the first 4 bytes of BOUNDSHEET) is not encrypted
    if (!PLAIN.has(type)) f(pos + (type === R.BOUNDSHEET ? 8 : 4), Math.min(pos + 4 + length, stream.length), length, type)
    pos += 4 + length
  }
}

/** XOR obfuscation, in place: which of the 16 bytes is used goes by the place in the stream and the record's length */
function decryptXor(stream: Uint8Array, start: number, bytes: Uint8Array) {
  // Some files have another 16th byte than [MS-OFFCRYPTO] gives. The bytes at its place are much like those at the
  // other 15 (many a 0): it is the one that makes them so, where the given one clearly does not. Pictures are left out:
  // compressed, their bytes are all alike frequent, and of one with 4 bytes a pixel that place sees one color only.
  const others = new Uint32Array(256)
  const last = new Uint32Array(256)
  eachEncrypted(stream, start, (from, to, length, type) => {
    if (PICTURES.has(type)) return
    for (let i = from; i < to; i++) {
      const place = (i + length) & 15
      if (place < 15) others[stream[i] ^ bytes[place]]++
      else last[stream[i]]++
    }
  })
  const likeness = Array.from({ length: 256 }, (_, key) => last.reduce((sum, n, byte) => sum + n * others[byte ^ key], 0))
  const best = likeness.indexOf(Math.max(...likeness))
  if (likeness[best] > 2 * likeness[bytes[15]]) bytes[15] = best

  eachEncrypted(stream, start, (from, to, length) => {
    for (let i = from; i < to; i++) {
      const x = stream[i] ^ bytes[(i + length) & 15]
      stream[i] = (x << 3) | (x >> 5)
    }
  })
}
