/**
 * A Word document with a password to open ([MS-DOC] 2.2.6): its text, tables and pictures are in three encrypted
 * streams. They are decrypted before the document is read, so the reader sees one without a password.
 */
import { openRc4 } from '../../crypto/cryptoapi'
import { openXor } from '../../crypto/xor'
import type { Cfb } from '../cfb'

/** bytes of a block, each encrypted with a key of its own */
const BLOCK = 512
/** bytes at the start of WordDocument written as they are */
const PLAIN = 68
/** flags of the FIB (at 0x0A) */
const ENCRYPTED = 0x0100
const TABLE_1 = 0x0200
const OBFUSCATED = 0x8000

/**
 * Puts the streams decrypted in place of the encrypted ones; a document that is not encrypted stays as it is.
 * True when it took the password given. Fails as `openRc4` and `openXor` do.
 */
export function decryptDoc(cfb: Cfb, password: string | undefined): boolean {
  const wd = cfb.stream('WordDocument')
  // (a cut-short or older document: its reader says so)
  if (!wd || wd.length < PLAIN) return false
  const fib = new DataView(wd.buffer, wd.byteOffset, PLAIN)
  const flags = fib.getUint16(0x0a, true)
  if (fib.getUint16(0, true) !== 0xa5ec || fib.getUint16(2, true) < 0xc0 || !(flags & ENCRYPTED)) return false
  const tableName = flags & TABLE_1 ? '1Table' : '0Table'
  const table = cfb.stream(tableName)
  if (!table) throw new Error(`Word document is damaged (no ${tableName} stream)`)
  const { decrypt, byPassword } = flags & OBFUSCATED ? xor(fib, password) : rc4(table, password)
  const head = wd.slice(0, PLAIN)
  decrypt(wd).set(head)
  fib.setUint16(0x0a, flags & ~(ENCRYPTED | OBFUSCATED), true)
  cfb.replace('WordDocument', wd)
  // (an RC4 description is garbled by this, but nothing refers to it any more)
  cfb.replace(tableName, decrypt(table))
  const data = cfb.stream('Data')
  if (data) cfb.replace('Data', decrypt(data))
  return byPassword
}

/** decrypts a stream, in place */
interface Decryption {
  decrypt(data: Uint8Array): Uint8Array
  byPassword: boolean
}

/** RC4: the description of the encryption is at the start of the table stream */
function rc4(table: Uint8Array, password: string | undefined): Decryption {
  const { block, byPassword } = openRc4(table, password)
  const decrypt = (data: Uint8Array) => {
    for (let at = 0; at < data.length; at += BLOCK) block(at / BLOCK).apply(data.subarray(at, at + BLOCK))
    return data
  }
  return { decrypt, byPassword }
}

/** XOR obfuscation: the verifier and the key are in the FIB (lKey) */
function xor(fib: DataView, password: string | undefined): Decryption {
  const { bytes, byPassword } = openXor(fib.getUint16(0x10, true), fib.getUint16(0x0e, true), password)
  const decrypt = (data: Uint8Array) => {
    // a 0, and a byte that would become one, is written as it is
    for (let i = 0; i < data.length; i++) if (data[i] && data[i] !== bytes[i & 15]) data[i] ^= bytes[i & 15]
    return data
  }
  return { decrypt, byPassword }
}
