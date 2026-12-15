/**
 * Test-only: produce encrypted PDFs (AES-128 / AES-256, optionally with object streams and an xref
 * stream, like Acrobat writes them) from a plain pdf-lib file, with our own primitives. pdf.js opening
 * the result is the independent check that both this writer and our decryption are right.
 */
import { PDFDict, PDFDocument, PDFHexString, PDFName, PDFRawStream, PDFRef, PDFStream, type PDFObject } from 'pdf-lib';
import { aesCbcEncrypt, md5, randomBytes, rc4 } from './crypto';
import { SecurityHandler, hash2b } from './security';
import { serializeObject } from './writer';

const PAD = new Uint8Array([
  0x28, 0xbf, 0x4e, 0x5e, 0x4e, 0x75, 0x8a, 0x41, 0x64, 0x00, 0x4e, 0x56, 0xff, 0xfa, 0x01, 0x08, 0x2e, 0x2e, 0x00, 0xb6, 0xd0, 0x68, 0x3e, 0x80, 0x2f, 0x0c, 0xa9,
  0xfe, 0x64, 0x53, 0x69, 0x7a,
]);
const hex = (b: Uint8Array) => Array.from(b, (x) => x.toString(16).padStart(2, '0')).join('');
const latin1 = (s: string) => Uint8Array.from(s, (c) => c.charCodeAt(0));
const cat = (...p: Uint8Array[]) => {
  const o = new Uint8Array(p.reduce((n, x) => n + x.length, 0));
  let i = 0;
  for (const x of p) {
    o.set(x, i);
    i += x.length;
  }
  return o;
};
const padPw = (s: string) => cat(latin1(s), PAD).subarray(0, 32);

function bytesOf(o: PDFObject): Uint8Array {
  const b = new Uint8Array(o.sizeInBytes());
  o.copyBytesInto(b, 0);
  return b;
}

export async function makeEncrypted(plain: Uint8Array, o: { method: 'aesv2' | 'aesv3'; user: string; owner: string; objStm: boolean }): Promise<Uint8Array> {
  const doc = await PDFDocument.load(plain, { updateMetadata: false });
  const ctx = doc.context;
  const id0 = randomBytes(16);
  const P = -3904;
  let key: Uint8Array;
  let enc: Record<string, unknown>;
  if (o.method === 'aesv3') {
    key = randomBytes(32);
    const uvs = randomBytes(8), uks = randomBytes(8), ovs = randomBytes(8), oks = randomBytes(8);
    const up = new TextEncoder().encode(o.user);
    const op = new TextEncoder().encode(o.owner);
    const none = new Uint8Array(0);
    const U = cat(await hash2b(up, uvs, none, true), uvs, uks);
    const UE = aesCbcEncrypt(await hash2b(up, uks, none, true), new Uint8Array(16), key, false);
    const O = cat(await hash2b(op, ovs, U, true), ovs, oks);
    const OE = aesCbcEncrypt(await hash2b(op, oks, U, true), new Uint8Array(16), key, false);
    const perms = aesCbcEncrypt(key, new Uint8Array(16), cat(new Uint8Array([P & 255, (P >> 8) & 255, (P >> 16) & 255, (P >> 24) & 255, 255, 255, 255, 255]), latin1('Tadb'), randomBytes(4)), false);
    enc = { Filter: 'Standard', V: 5, R: 6, Length: 256, P, CF: { StdCF: { AuthEvent: 'DocOpen', CFM: 'AESV3', Length: 32 } }, StmF: 'StdCF', StrF: 'StdCF', O: PDFHexString.of(hex(O)), U: PDFHexString.of(hex(U)), OE: PDFHexString.of(hex(OE)), UE: PDFHexString.of(hex(UE)), Perms: PDFHexString.of(hex(perms)) };
  } else {
    // R4 (algorithms 3 and 5), 128-bit.
    let ok = md5(padPw(o.owner));
    for (let i = 0; i < 50; i++) ok = md5(ok);
    let O: Uint8Array = padPw(o.user);
    for (let i = 0; i <= 19; i++) O = rc4(ok.map((b) => b ^ i), O);
    const p = new Uint8Array([P & 255, (P >> 8) & 255, (P >> 16) & 255, (P >> 24) & 255]);
    let k = md5(cat(padPw(o.user), O, p, id0));
    for (let i = 0; i < 50; i++) k = md5(k.subarray(0, 16));
    key = k.slice(0, 16);
    let x = md5(cat(PAD, id0));
    for (let i = 0; i <= 19; i++) x = rc4(key.map((b) => b ^ i), x);
    const U = cat(x, new Uint8Array(16));
    enc = { Filter: 'Standard', V: 4, R: 4, Length: 128, P, CF: { StdCF: { AuthEvent: 'DocOpen', CFM: 'AESV2', Length: 16 } }, StmF: 'StdCF', StrF: 'StdCF', O: PDFHexString.of(hex(O)), U: PDFHexString.of(hex(U)) };
  }
  const encRef = ctx.register(ctx.obj(enc as never));
  ctx.trailerInfo.Encrypt = encRef;
  ctx.trailerInfo.ID = ctx.obj([PDFHexString.of(hex(id0)), PDFHexString.of(hex(id0))]);
  const c = { crypt: SecurityHandler.withKey(key, o.method), cipher: new WeakSet<Uint8Array>(), encryptRef: encRef };

  const all = ctx.enumerateIndirectObjects();
  const members = o.objStm ? all.filter(([r, obj]) => r !== encRef && !(obj instanceof PDFStream) && r.generationNumber === 0) : [];
  const memberSet = new Set(members.map(([r]) => r));
  const parts: Uint8Array[] = [latin1('%PDF-1.7\n%âãÏÓ\n')];
  let pos = parts[0].length;
  const entries = new Map<number, [number, number, number]>();
  for (const [ref, obj] of all) {
    if (memberSet.has(ref)) continue;
    const b = serializeObject(ref, obj, ctx, c);
    entries.set(ref.objectNumber, [1, pos, ref.generationNumber]);
    parts.push(b);
    pos += b.length;
  }
  let next = ctx.largestObjectNumber + 1;
  if (members.length) {
    const stmNum = next++;
    let head = '';
    const bodies: Uint8Array[] = [];
    let off = 0;
    members.forEach(([ref, obj], i) => {
      const b = cat(bytesOf(obj), latin1('\n'));
      head += `${ref.objectNumber} ${off} `;
      bodies.push(b);
      off += b.length;
      entries.set(ref.objectNumber, [2, stmNum, i]);
    });
    const headB = latin1(head + '\n');
    const stm = PDFRawStream.of(ctx.obj({ Type: 'ObjStm', N: members.length, First: headB.length }) as never, cat(headB, ...bodies));
    const b = serializeObject(PDFRef.of(stmNum, 0), stm, ctx, c);
    entries.set(stmNum, [1, pos, 0]);
    parts.push(b);
    pos += b.length;
  }
  const xrefNum = next++;
  entries.set(xrefNum, [1, pos, 0]);
  const data = new Uint8Array(next * 7);
  for (let n = 0; n < next; n++) {
    const [t, f2, f3] = entries.get(n) ?? [0, 0, n === 0 ? 65535 : 0];
    data.set([t, (f2 >>> 24) & 255, (f2 >>> 16) & 255, (f2 >>> 8) & 255, f2 & 255, (f3 >> 8) & 255, f3 & 255], n * 7);
  }
  const t = ctx.trailerInfo;
  const xdict = ctx.obj({ Type: 'XRef', Size: next, W: [1, 4, 2], Root: t.Root, Encrypt: encRef, ID: t.ID } as never) as unknown as PDFDict;
  if (t.Info) xdict.set(PDFName.of('Info'), t.Info as PDFObject);
  xdict.set(PDFName.of('Index'), ctx.obj([0, next]));
  parts.push(serializeObject(PDFRef.of(xrefNum, 0), PDFRawStream.of(xdict, data), ctx, null), latin1(`startxref\n${pos}\n%%EOF\n`));
  return cat(...parts);
}
