/**
 * MD5 (RFC 1321), for the files Office 97 and 2000 encrypted ([MS-OFFCRYPTO] 2.3.6). Not one of the hashes of `sha.ts`:
 * a newer file that names it is not read. In the engine's own code: `crypto.subtle` has no MD5.
 */
const K = Int32Array.from({ length: 64 }, (_, i) => Math.floor(Math.abs(Math.sin(i + 1)) * 2 ** 32))
/** the rotations of each round, four in turn */
const S = [7, 12, 17, 22, 5, 9, 14, 20, 4, 11, 16, 23, 6, 10, 15, 21]

export function md5(data: Uint8Array): Uint8Array {
  // the message, a 1 bit, zeros, and its length in bits (up to 2^32 bytes) at the end of a block of 64 bytes
  const padded = new Uint8Array(Math.ceil((data.length + 9) / 64) * 64)
  padded.set(data)
  padded[data.length] = 0x80
  const dv = new DataView(padded.buffer)
  dv.setUint32(padded.length - 8, data.length * 8, true)
  dv.setUint32(padded.length - 4, Math.floor(data.length / 2 ** 29), true)

  const h = Int32Array.of(0x67452301, 0xefcdab89, 0x98badcfe, 0x10325476)
  for (let at = 0; at < padded.length; at += 64) {
    let [a, b, c, d] = h
    for (let i = 0; i < 64; i++) {
      const round = i >> 4
      const f = round === 0 ? (b & c) | (~b & d) : round === 1 ? (d & b) | (~d & c) : round === 2 ? b ^ c ^ d : c ^ (b | ~d)
      const word = round === 0 ? i : round === 1 ? 5 * i + 1 : round === 2 ? 3 * i + 5 : 7 * i
      const x = (a + f + K[i] + dv.getInt32(at + (word % 16) * 4, true)) | 0
      const s = S[round * 4 + (i % 4)]
      a = d
      d = c
      c = b
      b = (b + ((x << s) | (x >>> (32 - s)))) | 0
    }
    h[0] += a
    h[1] += b
    h[2] += c
    h[3] += d
  }
  const out = new DataView(new ArrayBuffer(16))
  h.forEach((v, i) => out.setInt32(i * 4, v, true))
  return new Uint8Array(out.buffer)
}
