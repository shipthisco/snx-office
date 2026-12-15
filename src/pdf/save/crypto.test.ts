import { describe, expect, it } from 'vitest';
import { aesCbcDecrypt, aesCbcEncrypt, md5, rc4 } from './crypto';

// node:crypto as a reference implementation (no @types/node in this project).
interface Hash {
  update(d: Uint8Array): Hash;
  digest(enc: 'hex'): string;
}
interface Cipher {
  update(d: Uint8Array): Uint8Array;
  final(): Uint8Array;
  setAutoPadding(on: boolean): Cipher;
}
interface NodeCrypto {
  createHash(alg: string): Hash;
  createCipheriv(alg: string, key: Uint8Array, iv: Uint8Array): Cipher;
}
const MOD = 'node:crypto';
const { createHash, createCipheriv } = (await import(/* @vite-ignore */ MOD)) as NodeCrypto;

const enc = (s: string) => new TextEncoder().encode(s);
const hex = (b: Uint8Array) => Array.from(b, (x) => x.toString(16).padStart(2, '0')).join('');
const cat = (a: Uint8Array, b: Uint8Array) => Uint8Array.from([...a, ...b]);

describe('crypto primitives', () => {
  it('md5 matches node for many lengths', () => {
    for (const n of [0, 1, 55, 56, 63, 64, 65, 200, 1000]) {
      const d = new Uint8Array(n).map((_, i) => (i * 31 + 7) & 0xff);
      expect(hex(md5(d))).toBe(createHash('md5').update(d).digest('hex'));
    }
    expect(hex(md5(enc('abc')))).toBe('900150983cd24fb0d6963f7d28e17f72');
  });

  it('rc4 matches node and is symmetric', () => {
    const key = enc('Key');
    const out = rc4(key, enc('Plaintext'));
    expect(hex(out)).toBe('bbf316e8d940af0ad3');
    expect(new TextDecoder().decode(rc4(key, out))).toBe('Plaintext');
  });

  it('aes-128/256 cbc matches node', () => {
    for (const kl of [16, 32]) {
      const key = new Uint8Array(kl).map((_, i) => i * 7 + 1);
      const iv = new Uint8Array(16).map((_, i) => 255 - i);
      for (const n of [0, 5, 16, 33, 100]) {
        const d = new Uint8Array(n).map((_, i) => i ^ 0x5a);
        const c = createCipheriv(kl === 16 ? 'aes-128-cbc' : 'aes-256-cbc', key, iv);
        const ref = cat(c.update(d), c.final());
        const mine = aesCbcEncrypt(key, iv, d);
        expect(hex(mine)).toBe(hex(ref));
        expect(hex(aesCbcDecrypt(key, iv, mine))).toBe(hex(d));
      }
      const d = new Uint8Array(32).map((_, i) => i);
      const c = createCipheriv(kl === 16 ? 'aes-128-cbc' : 'aes-256-cbc', key, iv).setAutoPadding(false);
      expect(hex(aesCbcEncrypt(key, iv, d, false))).toBe(hex(cat(c.update(d), c.final())));
    }
  });
});
