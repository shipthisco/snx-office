/**
 * Small, dependency-free cipher primitives for the PDF standard security handler: MD5, RC4 and
 * AES (128/256, CBC). Synchronous so object encryption can run inline while serialising; only the
 * few objects a save writes are ever processed, so table-free code is fast enough.
 * SHA-2 comes from WebCrypto (see security.ts).
 */

// ---------- MD5 (RFC 1321) ----------

const MD5_S = [7, 12, 17, 22, 7, 12, 17, 22, 7, 12, 17, 22, 7, 12, 17, 22, 5, 9, 14, 20, 5, 9, 14, 20, 5, 9, 14, 20, 5, 9, 14, 20, 4, 11, 16, 23, 4, 11, 16, 23, 4, 11, 16, 23, 4, 11, 16, 23, 6, 10, 15, 21, 6, 10, 15, 21, 6, 10, 15, 21, 6, 10, 15, 21];
const MD5_K = Array.from({ length: 64 }, (_, i) => Math.floor(Math.abs(Math.sin(i + 1)) * 2 ** 32) | 0);

export function md5(data: Uint8Array): Uint8Array {
  const len = data.length;
  const padded = new Uint8Array(((len + 72) >>> 6) << 6);
  padded.set(data);
  padded[len] = 0x80;
  const bits = len * 8;
  const n = padded.length;
  padded[n - 8] = bits & 0xff;
  padded[n - 7] = (bits >>> 8) & 0xff;
  padded[n - 6] = (bits >>> 16) & 0xff;
  padded[n - 5] = (bits >>> 24) & 0xff;
  padded[n - 4] = Math.floor(len / 0x20000000) & 0xff;
  let a0 = 0x67452301,
    b0 = 0xefcdab89 | 0,
    c0 = 0x98badcfe | 0,
    d0 = 0x10325476;
  const w = new Int32Array(16);
  for (let off = 0; off < n; off += 64) {
    for (let i = 0; i < 16; i++) {
      const j = off + i * 4;
      w[i] = padded[j] | (padded[j + 1] << 8) | (padded[j + 2] << 16) | (padded[j + 3] << 24);
    }
    let a = a0,
      b = b0,
      c = c0,
      d = d0;
    for (let i = 0; i < 64; i++) {
      let f: number, g: number;
      if (i < 16) {
        f = (b & c) | (~b & d);
        g = i;
      } else if (i < 32) {
        f = (d & b) | (~d & c);
        g = (5 * i + 1) & 15;
      } else if (i < 48) {
        f = b ^ c ^ d;
        g = (3 * i + 5) & 15;
      } else {
        f = c ^ (b | ~d);
        g = (7 * i) & 15;
      }
      const tmp = d;
      d = c;
      c = b;
      const x = (a + f + MD5_K[i] + w[g]) | 0;
      b = (b + ((x << MD5_S[i]) | (x >>> (32 - MD5_S[i])))) | 0;
      a = tmp;
    }
    a0 = (a0 + a) | 0;
    b0 = (b0 + b) | 0;
    c0 = (c0 + c) | 0;
    d0 = (d0 + d) | 0;
  }
  const out = new Uint8Array(16);
  [a0, b0, c0, d0].forEach((v, i) => {
    out[i * 4] = v & 0xff;
    out[i * 4 + 1] = (v >>> 8) & 0xff;
    out[i * 4 + 2] = (v >>> 16) & 0xff;
    out[i * 4 + 3] = (v >>> 24) & 0xff;
  });
  return out;
}

// ---------- RC4 ----------

export function rc4(key: Uint8Array, data: Uint8Array): Uint8Array {
  const s = new Uint8Array(256);
  for (let i = 0; i < 256; i++) s[i] = i;
  for (let i = 0, j = 0; i < 256; i++) {
    j = (j + s[i] + key[i % key.length]) & 0xff;
    const t = s[i];
    s[i] = s[j];
    s[j] = t;
  }
  const out = new Uint8Array(data.length);
  for (let k = 0, i = 0, j = 0; k < data.length; k++) {
    i = (i + 1) & 0xff;
    j = (j + s[i]) & 0xff;
    const t = s[i];
    s[i] = s[j];
    s[j] = t;
    out[k] = data[k] ^ s[(s[i] + s[j]) & 0xff];
  }
  return out;
}

// ---------- AES (FIPS-197) ----------

const SBOX = new Uint8Array(256);
const INV = new Uint8Array(256);
(() => {
  // Build the S-box from the multiplicative inverse in GF(2^8) and the affine transform.
  let p = 1,
    q = 1;
  do {
    p = p ^ ((p << 1) & 0xff) ^ (p & 0x80 ? 0x1b : 0);
    q ^= q << 1;
    q ^= q << 2;
    q ^= q << 4;
    q &= 0xff;
    if (q & 0x80) q ^= 0x09;
    const x = q ^ ((q << 1) | (q >>> 7)) ^ ((q << 2) | (q >>> 6)) ^ ((q << 3) | (q >>> 5)) ^ ((q << 4) | (q >>> 4));
    SBOX[p] = (x ^ 0x63) & 0xff;
  } while (p !== 1);
  SBOX[0] = 0x63;
  for (let i = 0; i < 256; i++) INV[SBOX[i]] = i;
})();

const xt = (b: number) => ((b << 1) ^ (b & 0x80 ? 0x1b : 0)) & 0xff;
function mul(a: number, b: number): number {
  let r = 0;
  while (b) {
    if (b & 1) r ^= a;
    a = xt(a);
    b >>= 1;
  }
  return r;
}

export class Aes {
  private rk: Uint8Array;
  private rounds: number;

  constructor(key: Uint8Array) {
    const nk = key.length / 4;
    if (nk !== 4 && nk !== 6 && nk !== 8) throw new Error('Bad AES key length');
    this.rounds = nk + 6;
    const total = 16 * (this.rounds + 1);
    const w = new Uint8Array(total);
    w.set(key);
    let rcon = 1;
    for (let i = key.length; i < total; i += 4) {
      let t0 = w[i - 4],
        t1 = w[i - 3],
        t2 = w[i - 2],
        t3 = w[i - 1];
      const word = i / 4;
      if (word % nk === 0) {
        [t0, t1, t2, t3] = [SBOX[t1] ^ rcon, SBOX[t2], SBOX[t3], SBOX[t0]];
        rcon = xt(rcon);
      } else if (nk > 6 && word % nk === 4) {
        [t0, t1, t2, t3] = [SBOX[t0], SBOX[t1], SBOX[t2], SBOX[t3]];
      }
      const b = i - key.length;
      w[i] = w[b] ^ t0;
      w[i + 1] = w[b + 1] ^ t1;
      w[i + 2] = w[b + 2] ^ t2;
      w[i + 3] = w[b + 3] ^ t3;
    }
    this.rk = w;
  }

  encryptBlock(s: Uint8Array): void {
    const rk = this.rk;
    for (let i = 0; i < 16; i++) s[i] ^= rk[i];
    for (let r = 1; r <= this.rounds; r++) {
      for (let i = 0; i < 16; i++) s[i] = SBOX[s[i]];
      shiftRows(s);
      if (r !== this.rounds)
        for (let c = 0; c < 16; c += 4) {
          const a0 = s[c],
            a1 = s[c + 1],
            a2 = s[c + 2],
            a3 = s[c + 3];
          const all = a0 ^ a1 ^ a2 ^ a3;
          s[c] ^= all ^ xt(a0 ^ a1);
          s[c + 1] ^= all ^ xt(a1 ^ a2);
          s[c + 2] ^= all ^ xt(a2 ^ a3);
          s[c + 3] ^= all ^ xt(a3 ^ a0);
        }
      const o = r * 16;
      for (let i = 0; i < 16; i++) s[i] ^= rk[o + i];
    }
  }

  decryptBlock(s: Uint8Array): void {
    const rk = this.rk;
    const last = this.rounds * 16;
    for (let i = 0; i < 16; i++) s[i] ^= rk[last + i];
    for (let r = this.rounds - 1; r >= 0; r--) {
      invShiftRows(s);
      for (let i = 0; i < 16; i++) s[i] = INV[s[i]];
      const o = r * 16;
      for (let i = 0; i < 16; i++) s[i] ^= rk[o + i];
      if (r !== 0)
        for (let c = 0; c < 16; c += 4) {
          const a0 = s[c],
            a1 = s[c + 1],
            a2 = s[c + 2],
            a3 = s[c + 3];
          s[c] = mul(a0, 14) ^ mul(a1, 11) ^ mul(a2, 13) ^ mul(a3, 9);
          s[c + 1] = mul(a0, 9) ^ mul(a1, 14) ^ mul(a2, 11) ^ mul(a3, 13);
          s[c + 2] = mul(a0, 13) ^ mul(a1, 9) ^ mul(a2, 14) ^ mul(a3, 11);
          s[c + 3] = mul(a0, 11) ^ mul(a1, 13) ^ mul(a2, 9) ^ mul(a3, 14);
        }
    }
  }
}

function shiftRows(s: Uint8Array): void {
  let t = s[1];
  s[1] = s[5];
  s[5] = s[9];
  s[9] = s[13];
  s[13] = t;
  t = s[2];
  s[2] = s[10];
  s[10] = t;
  t = s[6];
  s[6] = s[14];
  s[14] = t;
  t = s[15];
  s[15] = s[11];
  s[11] = s[7];
  s[7] = s[3];
  s[3] = t;
}

function invShiftRows(s: Uint8Array): void {
  let t = s[13];
  s[13] = s[9];
  s[9] = s[5];
  s[5] = s[1];
  s[1] = t;
  t = s[2];
  s[2] = s[10];
  s[10] = t;
  t = s[6];
  s[6] = s[14];
  s[14] = t;
  t = s[3];
  s[3] = s[7];
  s[7] = s[11];
  s[11] = s[15];
  s[15] = t;
}

/** AES-CBC encrypt. `pad` adds PKCS#7 padding (PDF strings and streams); without it the length must be a multiple of 16. */
export function aesCbcEncrypt(key: Uint8Array, iv: Uint8Array, data: Uint8Array, pad = true): Uint8Array {
  const aes = new Aes(key);
  const padLen = pad ? 16 - (data.length % 16) : 0;
  const out = new Uint8Array(data.length + padLen);
  out.set(data);
  out.fill(padLen, data.length);
  const block = new Uint8Array(16);
  let prev = iv;
  for (let off = 0; off < out.length; off += 16) {
    for (let i = 0; i < 16; i++) block[i] = out[off + i] ^ prev[i];
    aes.encryptBlock(block);
    out.set(block, off);
    prev = out.subarray(off, off + 16);
  }
  return out;
}

/** AES-CBC decrypt; strips PKCS#7 padding when `pad` (tolerant of bad padding, like other readers). */
export function aesCbcDecrypt(key: Uint8Array, iv: Uint8Array, data: Uint8Array, pad = true): Uint8Array {
  const aes = new Aes(key);
  const n = data.length - (data.length % 16);
  const out = new Uint8Array(n);
  const block = new Uint8Array(16);
  let prev = iv;
  for (let off = 0; off < n; off += 16) {
    block.set(data.subarray(off, off + 16));
    aes.decryptBlock(block);
    for (let i = 0; i < 16; i++) out[off + i] = block[i] ^ prev[i];
    prev = data.subarray(off, off + 16);
  }
  if (!pad || !n) return out;
  const p = out[n - 1];
  return p >= 1 && p <= 16 ? out.subarray(0, n - p) : out;
}

export function randomBytes(n: number): Uint8Array {
  const out = new Uint8Array(n);
  const c = (globalThis as { crypto?: { getRandomValues?: (a: Uint8Array) => Uint8Array } }).crypto;
  if (c?.getRandomValues) c.getRandomValues(out);
  else for (let i = 0; i < n; i++) out[i] = Math.floor(Math.random() * 256);
  return out;
}
