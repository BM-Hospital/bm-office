/**
 * RC4, the stream cipher of the encrypted Office 97-2003 files ([MS-OFFCRYPTO] 2.3.5). In the engine's own code for
 * the reason `sha.ts` gives, and `crypto.subtle` has no RC4 at all.
 */
export class Rc4 {
  private s = new Uint8Array(256)
  private i = 0
  private j = 0

  constructor(key: Uint8Array) {
    const s = this.s
    for (let i = 0; i < 256; i++) s[i] = i
    for (let i = 0, j = 0; i < 256; i++) {
      j = (j + s[i] + key[i % key.length]) & 255
      const t = s[i]
      s[i] = s[j]
      s[j] = t
    }
  }

  /** decrypts (or encrypts) `data` in place, going on in the key stream */
  apply(data: Uint8Array): Uint8Array {
    const s = this.s
    let { i, j } = this
    for (let k = 0; k < data.length; k++) {
      i = (i + 1) & 255
      j = (j + s[i]) & 255
      const t = s[i]
      s[i] = s[j]
      s[j] = t
      data[k] ^= s[(s[i] + s[j]) & 255]
    }
    this.i = i
    this.j = j
    return data
  }
}
