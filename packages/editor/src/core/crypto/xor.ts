/**
 * XOR obfuscation ([MS-OFFCRYPTO] 2.3.7, method 1), of the oldest .doc and .xls files with a password: a key and a
 * verifier of 16 bits each, which the file has too, and 16 bytes that the data is combined with over and over.
 */
import { tryPasswords } from './cryptoapi'

/** a password counts up to here */
const MAX_LENGTH = 15
const INITIAL = [0xe1f0, 0x1d0f, 0xcc9c, 0x84c0, 0x110c, 0x0e10, 0xf1ce, 0x313e, 0x1872, 0xe139, 0xd40f, 0x84f9, 0x280c, 0xa96a, 0x4ec3]
/** what a character's lowest bit adds to the key, by its place from the 15th back; each higher bit adds the double (`twice`) */
const MATRIX = [0xaefc, 0x7b61, 0x4563, 0x0375, 0xd849, 0x6f45, 0xeb23, 0x47d3, 0xb861, 0x45a0, 0xaa51, 0x76b4, 0x3730, 0x3331, 0x1021]
const PAD = [0xbb, 0xff, 0xff, 0xba, 0xff, 0xff, 0xb9, 0x80, 0x00, 0xbe, 0x0f, 0x00, 0xbf, 0x0f, 0x00]

const twice = (v: number) => ((v << 1) & 0xffff) ^ (v & 0x8000 ? 0x1021 : 0)

/** the key, the verifier and the 16 bytes of a password (which is not empty) */
export function xorKeys(password: string): { key: number; verifier: number; bytes: Uint8Array } {
  // of a character its low byte, or the high one when that is 0
  const chars = Array.from({ length: Math.min(password.length, MAX_LENGTH) }, (_, i) => password.charCodeAt(i) & 0xff || password.charCodeAt(i) >> 8)
  const n = chars.length
  let verifier = 0
  for (const c of [n, ...chars].reverse()) verifier = ((verifier >> 14) & 1) ^ ((verifier << 1) & 0x7fff) ^ c
  let key = INITIAL[n - 1]
  chars.forEach((c, i) => {
    let v = MATRIX[MAX_LENGTH - n + i]
    for (let bit = 0; bit < 7; bit++, v = twice(v)) if ((c >> bit) & 1) key ^= v
  })
  const bytes = Uint8Array.from([...chars, ...PAD.slice(0, 16 - n)], (c, i) => {
    const x = c ^ (i % 2 ? key >> 8 : key & 0xff)
    return (x >> 1) | (x << 7)
  })
  return { key, verifier: verifier ^ 0xce4b, bytes }
}

/** The 16 bytes, when the password is that of the file's `key` and `verifier`. Fails with a `PasswordError`. */
export function openXor(key: number, verifier: number, password: string | undefined): { bytes: Uint8Array; byPassword: boolean } {
  const { opened, byPassword } = tryPasswords((pw) => {
    const keys = pw ? xorKeys(pw) : null
    return keys?.key === key && keys.verifier === verifier ? keys.bytes : null
  }, password)
  return { bytes: opened, byPassword }
}
