/**
 * PDF standard security handler (ISO 32000-2 §7.6.4): recovers the file key from the user or owner
 * password (an empty user password covers "restrictions only" files) and encrypts / decrypts
 * strings and streams per object. Supports RC4 40–128 bit (R2–R4), AES-128 (AESV2) and AES-256
 * (R5/R6, AESV3). The file keeps its original encryption when we save: the same key, /Encrypt and /ID.
 */
import { PDFArray, PDFBool, PDFDict, PDFHexString, PDFName, PDFNumber, PDFString, type PDFContext } from 'pdf-lib';
import { aesCbcDecrypt, aesCbcEncrypt, md5, randomBytes, rc4 } from './crypto';

export type CryptMethod = 'none' | 'rc4' | 'aesv2' | 'aesv3';

export class WrongPasswordError extends Error {
  constructor() {
    super('The password for this encrypted PDF is missing or incorrect.');
  }
}

const PAD = new Uint8Array([
  0x28, 0xbf, 0x4e, 0x5e, 0x4e, 0x75, 0x8a, 0x41, 0x64, 0x00, 0x4e, 0x56, 0xff, 0xfa, 0x01, 0x08, 0x2e, 0x2e, 0x00, 0xb6, 0xd0, 0x68, 0x3e, 0x80, 0x2f, 0x0c, 0xa9,
  0xfe, 0x64, 0x53, 0x69, 0x7a,
]);

export function stringBytes(o: unknown): Uint8Array {
  if (o instanceof PDFString || o instanceof PDFHexString) return o.asBytes();
  return new Uint8Array(0);
}

function concat(...parts: Uint8Array[]): Uint8Array {
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
  let o = 0;
  for (const p of parts) {
    out.set(p, o);
    o += p.length;
  }
  return out;
}

const eq = (a: Uint8Array, b: Uint8Array, n: number) => {
  if (a.length < n || b.length < n) return false;
  for (let i = 0; i < n; i++) if (a[i] !== b[i]) return false;
  return true;
};

/** Latin-1 bytes for R2–R4 passwords (PDFDocEncoding agrees with Latin-1 for printable text). */
function latin1(s: string): Uint8Array {
  return Uint8Array.from(Array.from(s).slice(0, 32), (c) => {
    const v = c.codePointAt(0)!;
    return v < 256 ? v : 0x3f;
  });
}

function padPassword(pw: Uint8Array): Uint8Array {
  const out = new Uint8Array(32);
  out.set(pw.subarray(0, 32));
  out.set(PAD.subarray(0, 32 - Math.min(32, pw.length)), Math.min(32, pw.length));
  return out;
}

async function sha(alg: 'SHA-256' | 'SHA-384' | 'SHA-512', data: Uint8Array): Promise<Uint8Array> {
  const subtle = (globalThis as { crypto?: Crypto }).crypto?.subtle;
  if (!subtle) throw new Error('This environment cannot open AES-256 encrypted PDFs (no WebCrypto).');
  return new Uint8Array(await subtle.digest(alg, data as BufferSource));
}

/** Algorithm 2.A / 2.B hash for R5 (plain SHA-256) and R6 (iterated). */
export async function hash2b(pw: Uint8Array, salt: Uint8Array, udata: Uint8Array, r6: boolean): Promise<Uint8Array> {
  let k: Uint8Array = await sha('SHA-256', concat(pw, salt, udata));
  if (!r6) return k;
  let e: Uint8Array = new Uint8Array(0);
  for (let i = 0; i < 64 || e[e.length - 1] > i - 32; i++) {
    const unit = concat(pw, k, udata);
    const k1 = new Uint8Array(unit.length * 64);
    for (let j = 0; j < 64; j++) k1.set(unit, j * unit.length);
    e = aesCbcEncrypt(k.subarray(0, 16), k.subarray(16, 32), k1, false);
    let mod = 0;
    for (let j = 0; j < 16; j++) mod += e[j];
    mod %= 3;
    k = await sha(mod === 0 ? 'SHA-256' : mod === 1 ? 'SHA-384' : 'SHA-512', e);
  }
  return k.subarray(0, 32);
}

export class SecurityHandler {
  private constructor(
    private key: Uint8Array,
    readonly strMethod: CryptMethod,
    readonly stmMethod: CryptMethod,
    readonly encryptMetadata: boolean
  ) {}

  /** A handler for a known file key (used to create encrypted test files). */
  static withKey(key: Uint8Array, method: CryptMethod): SecurityHandler {
    return new SecurityHandler(key, method, method, true);
  }

  /** Authenticate `password` as user, then as owner password. Throws WrongPasswordError. */
  static async open(enc: PDFDict, id0: Uint8Array, password: string): Promise<SecurityHandler> {
    const num = (k: string, d: number) => {
      const v = enc.lookup(PDFName.of(k));
      return v instanceof PDFNumber ? v.asNumber() : d;
    };
    const filter = enc.lookup(PDFName.of('Filter'));
    if (filter instanceof PDFName && filter.asString() !== '/Standard') throw new Error(`Unsupported PDF security handler ${filter.asString()}.`);
    const V = num('V', 0);
    const R = num('R', 2);
    const O = stringBytes(enc.lookup(PDFName.of('O')));
    const U = stringBytes(enc.lookup(PDFName.of('U')));
    const P = num('P', 0) | 0;
    const em = enc.lookup(PDFName.of('EncryptMetadata'));
    const encryptMetadata = !(em instanceof PDFBool) || em.asBoolean();
    let strM: CryptMethod = 'rc4';
    let stmM: CryptMethod = 'rc4';
    if (V >= 4) {
      const cf = enc.lookup(PDFName.of('CF'));
      const methodOf = (name: unknown): CryptMethod => {
        if (!(name instanceof PDFName) || name.asString() === '/Identity') return 'none';
        const f = cf instanceof PDFDict ? cf.lookup(name) : undefined;
        const cfm = f instanceof PDFDict ? f.lookup(PDFName.of('CFM')) : undefined;
        const m = cfm instanceof PDFName ? cfm.asString() : '/None';
        if (m === '/AESV2') return 'aesv2';
        if (m === '/AESV3') return 'aesv3';
        if (m === '/V2') return 'rc4';
        return 'none';
      };
      strM = methodOf(enc.lookup(PDFName.of('StrF')));
      stmM = methodOf(enc.lookup(PDFName.of('StmF')));
    }
    if (R >= 5) {
      const pw = new TextEncoder().encode(password).subarray(0, 127);
      const r6 = R >= 6;
      const u48 = U.subarray(0, 48);
      let ik: Uint8Array | null = null;
      let wrapped: Uint8Array | null = null;
      if (eq(await hash2b(pw, U.subarray(32, 40), new Uint8Array(0), r6), U, 32)) {
        ik = await hash2b(pw, U.subarray(40, 48), new Uint8Array(0), r6);
        wrapped = stringBytes(enc.lookup(PDFName.of('UE')));
      } else if (eq(await hash2b(pw, O.subarray(32, 40), u48, r6), O, 32)) {
        ik = await hash2b(pw, O.subarray(40, 48), u48, r6);
        wrapped = stringBytes(enc.lookup(PDFName.of('OE')));
      }
      if (!ik || !wrapped || wrapped.length < 32) throw new WrongPasswordError();
      const key = aesCbcDecrypt(ik, new Uint8Array(16), wrapped.subarray(0, 32), false);
      return new SecurityHandler(key, V >= 4 ? strM : 'aesv3', V >= 4 ? stmM : 'aesv3', encryptMetadata);
    }
    const n = R === 2 ? 5 : Math.max(5, Math.min(16, num('Length', 40) / 8));
    const userKey = (pwPadded: Uint8Array): Uint8Array | null => {
      const p = new Uint8Array([P & 0xff, (P >>> 8) & 0xff, (P >>> 16) & 0xff, (P >>> 24) & 0xff]);
      const extra = R >= 4 && !encryptMetadata ? new Uint8Array([255, 255, 255, 255]) : new Uint8Array(0);
      let k = md5(concat(pwPadded, O.subarray(0, 32), p, id0, extra));
      if (R >= 3) for (let i = 0; i < 50; i++) k = md5(k.subarray(0, n));
      k = k.slice(0, n);
      if (R === 2) return eq(rc4(k, PAD), U, 32) ? k : null;
      let x = rc4(k, md5(concat(PAD, id0)));
      for (let i = 1; i <= 19; i++) x = rc4(k.map((b) => b ^ i), x);
      return eq(x, U, 16) ? k : null;
    };
    const pw = padPassword(latin1(password));
    let key = userKey(pw);
    if (!key) {
      // Owner password: recover the user password from /O.
      let k = md5(pw);
      if (R >= 3) for (let i = 0; i < 50; i++) k = md5(k);
      const ok = k.subarray(0, n);
      let user = O.subarray(0, 32);
      if (R === 2) user = rc4(ok, user);
      else for (let i = 19; i >= 0; i--) user = rc4(ok.map((b) => b ^ i), user);
      key = userKey(user);
    }
    if (!key) throw new WrongPasswordError();
    if (V < 4) strM = stmM = 'rc4';
    return new SecurityHandler(key, strM, stmM, encryptMetadata);
  }

  private objectKey(num: number, gen: number, method: CryptMethod): Uint8Array {
    if (method === 'aesv3') return this.key;
    const k = this.key;
    const salt = method === 'aesv2' ? [0x73, 0x41, 0x6c, 0x54] : [];
    const d = md5(new Uint8Array([...k, num & 0xff, (num >>> 8) & 0xff, (num >>> 16) & 0xff, gen & 0xff, (gen >>> 8) & 0xff, ...salt]));
    return d.subarray(0, Math.min(16, k.length + 5));
  }

  private run(data: Uint8Array, num: number, gen: number, method: CryptMethod, encrypt: boolean): Uint8Array {
    if (method === 'none') return data;
    const key = this.objectKey(num, gen, method);
    if (method === 'rc4') return rc4(key, data);
    if (encrypt) {
      const iv = randomBytes(16);
      return concat(iv, aesCbcEncrypt(key, iv, data));
    }
    if (data.length < 16) return new Uint8Array(0);
    return aesCbcDecrypt(key, data.subarray(0, 16), data.subarray(16));
  }

  decryptString(d: Uint8Array, num: number, gen: number): Uint8Array {
    return this.run(d, num, gen, this.strMethod, false);
  }
  encryptString(d: Uint8Array, num: number, gen: number): Uint8Array {
    return this.run(d, num, gen, this.strMethod, true);
  }
  decryptStream(d: Uint8Array, num: number, gen: number): Uint8Array {
    return this.run(d, num, gen, this.stmMethod, false);
  }
  encryptStream(d: Uint8Array, num: number, gen: number): Uint8Array {
    return this.run(d, num, gen, this.stmMethod, true);
  }

  /** Streams the handler leaves alone: XRef streams, unencrypted metadata, explicit Identity crypt filters. */
  skipsStream(dict: PDFDict): boolean {
    const type = dict.lookup(PDFName.of('Type'));
    if (type instanceof PDFName) {
      if (type.asString() === '/XRef') return true;
      if (type.asString() === '/Metadata' && !this.encryptMetadata) return true;
    }
    const filter = dict.lookup(PDFName.of('Filter'));
    const first = filter instanceof PDFArray ? filter.lookup(0) : filter;
    return first instanceof PDFName && first.asString() === '/Crypt';
  }
}

/** First /ID entry of the trailer (empty when missing). */
export function firstId(ctx: PDFContext): Uint8Array {
  const id = ctx.trailerInfo.ID;
  const arr = id instanceof PDFArray ? id : ctx.lookup(id as never);
  return arr instanceof PDFArray ? stringBytes(arr.lookup(0)) : new Uint8Array(0);
}
