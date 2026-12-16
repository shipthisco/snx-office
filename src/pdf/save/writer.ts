/**
 * Our own PDF serialisation, used where pdf-lib's writer is not enough:
 *  - incremental updates: only changed and new objects are appended after the untouched original
 *    bytes, with an xref section (table or stream, like the original) whose /Prev chains to the
 *    old one. Existing digital signatures keep covering exactly the bytes they signed.
 *  - encrypted output: strings and streams are encrypted with the file's own key, so encrypted
 *    files stay encrypted with the same passwords.
 * Change detection compares each object with a snapshot taken right after loading.
 */
import {
  PDFArray,
  PDFDict,
  PDFHexString,
  PDFName,
  PDFNumber,
  PDFRawStream,
  PDFRef,
  PDFStream,
  PDFString,
  type PDFContext,
  type PDFObject,
} from 'pdf-lib';
import type { SecurityHandler } from './security';

export interface Crypto {
  crypt: SecurityHandler;
  /** Original stream bytes that are still encrypted (written as they are). */
  cipher: WeakSet<Uint8Array>;
  encryptRef: PDFRef | null;
}

// ---------- change tracking ----------

interface Snap {
  obj: PDFObject;
  sig: string;
  contents?: Uint8Array;
}
export type Snapshot = Map<PDFRef, Snap>;

const sigOf = (o: PDFObject) => (o instanceof PDFStream ? o.dict.toString() : o.toString());

export function snapshot(ctx: PDFContext): Snapshot {
  const m: Snapshot = new Map();
  for (const [ref, obj] of ctx.enumerateIndirectObjects()) m.set(ref, { obj, sig: sigOf(obj), contents: obj instanceof PDFRawStream ? obj.contents : undefined });
  return m;
}

/** Objects that are new or differ from the snapshot, by object number. */
export function changedRefs(ctx: PDFContext, snap: Snapshot): PDFRef[] {
  const out: PDFRef[] = [];
  for (const [ref, obj] of ctx.enumerateIndirectObjects()) {
    const s = snap.get(ref);
    if (!s || s.obj !== obj || (obj instanceof PDFRawStream && obj.contents !== s.contents) || sigOf(obj) !== s.sig) out.push(ref);
  }
  return out;
}

/** Drop objects that nothing reachable from the trailer refers to (deleted pages, replaced appearances). */
export function collectGarbage(ctx: PDFContext): void {
  const seen = new Set<PDFRef>();
  const stack: PDFObject[] = [];
  const t = ctx.trailerInfo;
  for (const o of [t.Root, t.Info, t.Encrypt]) if (o) stack.push(o as PDFObject);
  while (stack.length) {
    const o = stack.pop()!;
    if (o instanceof PDFRef) {
      if (seen.has(o)) continue;
      seen.add(o);
      const v = ctx.lookup(o);
      if (v) stack.push(v);
    } else if (o instanceof PDFDict) for (const [, v] of o.entries()) stack.push(v);
    else if (o instanceof PDFArray) for (let i = 0; i < o.size(); i++) stack.push(o.get(i));
    else if (o instanceof PDFStream) stack.push(o.dict);
  }
  for (const [ref] of ctx.enumerateIndirectObjects()) if (!seen.has(ref)) ctx.delete(ref);
}

// ---------- serialisation ----------

const latin1 = (s: string) => {
  const b = new Uint8Array(s.length);
  for (let i = 0; i < s.length; i++) b[i] = s.charCodeAt(i) & 0xff;
  return b;
};

const hexOf = (b: Uint8Array) => {
  let s = '';
  for (let i = 0; i < b.length; i++) s += (b[i] < 16 ? '0' : '') + b[i].toString(16);
  return s;
};

function bytesOf(o: PDFObject): Uint8Array {
  const b = new Uint8Array(o.sizeInBytes());
  o.copyBytesInto(b, 0);
  return b;
}

/** Deep copy of direct containers with every string encrypted for object (num, gen). */
function encryptDirect(o: PDFObject, ctx: PDFContext, enc: (b: Uint8Array) => Uint8Array): PDFObject {
  if (o instanceof PDFString || o instanceof PDFHexString) return PDFHexString.of(hexOf(enc(o.asBytes())));
  if (o instanceof PDFDict) {
    const d = PDFDict.withContext(ctx);
    for (const [k, v] of o.entries()) d.set(k, encryptDirect(v, ctx, enc));
    return d;
  }
  if (o instanceof PDFArray) {
    const a = PDFArray.withContext(ctx);
    for (let i = 0; i < o.size(); i++) a.push(encryptDirect(o.get(i), ctx, enc));
    return a;
  }
  return o;
}

/** "n g obj … endobj" for one object, encrypted when the file is. */
export function serializeObject(ref: PDFRef, obj: PDFObject, ctx: PDFContext, c: Crypto | null): Uint8Array {
  let body: PDFObject = obj;
  if (c && ref !== c.encryptRef) {
    const num = ref.objectNumber;
    const gen = ref.generationNumber;
    const encStr = (b: Uint8Array) => c.crypt.encryptString(b, num, gen);
    if (obj instanceof PDFStream) {
      let data: Uint8Array;
      if (obj instanceof PDFRawStream && c.cipher.has(obj.contents)) data = obj.contents;
      else {
        const plain = obj.getContents();
        data = c.crypt.skipsStream(obj.dict) ? plain : c.crypt.encryptStream(plain, num, gen);
      }
      // Read the dictionary after getContents(): encoding streams fill in their Filter as they encode.
      body = PDFRawStream.of(encryptDirect(obj.dict, ctx, encStr) as PDFDict, data);
    } else body = encryptDirect(obj, ctx, encStr);
  }
  const head = latin1(`${ref.objectNumber} ${ref.generationNumber} obj\n`);
  const main = bytesOf(body);
  const tail = latin1('\nendobj\n');
  const out = new Uint8Array(head.length + main.length + tail.length);
  out.set(head);
  out.set(main, head.length);
  out.set(tail, head.length + main.length);
  return out;
}

// ---------- original file structure ----------

/** Offset of the last cross-reference section, and whether it is an xref stream. */
export function lastXref(bytes: Uint8Array): { offset: number; stream: boolean; size: number } {
  const tailStart = Math.max(0, bytes.length - 4096);
  const tail = new TextDecoder('latin1').decode(bytes.subarray(tailStart));
  const at = tail.lastIndexOf('startxref');
  if (at < 0) throw new Error('No cross-reference table found in the original file.');
  const offset = Number(/startxref\s+(\d+)/.exec(tail.slice(at))?.[1] ?? NaN);
  if (!Number.isFinite(offset) || offset >= bytes.length) throw new Error('Damaged cross-reference offset in the original file.');
  const head = new TextDecoder('latin1').decode(bytes.subarray(offset, Math.min(bytes.length, offset + 64)));
  const stream = !/^\s*xref/.test(head);
  let size = 0;
  if (stream) {
    const dict = new TextDecoder('latin1').decode(bytes.subarray(offset, Math.min(bytes.length, offset + 4096)));
    size = Number(/\/Size\s+(\d+)/.exec(dict)?.[1] ?? 0);
  } else {
    const trailerAt = tail.lastIndexOf('trailer', at);
    const m = trailerAt >= 0 ? /\/Size\s+(\d+)/.exec(tail.slice(trailerAt, at)) : null;
    size = Number(m?.[1] ?? 0);
  }
  return { offset, stream, size };
}

function trailerEntries(ctx: PDFContext): Record<string, PDFObject> {
  const t = ctx.trailerInfo;
  const e: Record<string, PDFObject> = { Root: t.Root as PDFObject };
  if (t.Info) e['Info'] = t.Info as PDFObject;
  if (t.Encrypt) e['Encrypt'] = t.Encrypt as PDFObject;
  if (t.ID) e['ID'] = t.ID as PDFObject;
  return e;
}

function dictOf(ctx: PDFContext, entries: Record<string, PDFObject | number | (number | PDFObject)[]>): PDFDict {
  const d = PDFDict.withContext(ctx);
  for (const k in entries) {
    const v = entries[k];
    d.set(PDFName.of(k), typeof v === 'number' ? PDFNumber.of(v) : Array.isArray(v) ? ctx.obj(v as never) : v);
  }
  return d;
}

function join(parts: Uint8Array[]): Uint8Array {
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
  let o = 0;
  for (const p of parts) {
    out.set(p, o);
    o += p.length;
  }
  return out;
}

/** Group sorted object numbers into [first, count] runs. */
function runs(nums: number[]): [number, number][] {
  const out: [number, number][] = [];
  for (const n of nums) {
    const last = out[out.length - 1];
    if (last && last[0] + last[1] === n) last[1]++;
    else out.push([n, 1]);
  }
  return out;
}

const pad = (n: number, w: number) => String(n).padStart(w, '0');

// ---------- writers ----------

/** Append an incremental update holding `refs` to the untouched original bytes. */
export function appendIncremental(original: Uint8Array, ctx: PDFContext, refs: PDFRef[], c: Crypto | null): Uint8Array {
  const prev = lastXref(original);
  const parts: Uint8Array[] = [original];
  let pos = original.length;
  const last = original[original.length - 1];
  if (last !== 0x0a && last !== 0x0d) {
    parts.push(latin1('\n'));
    pos++;
  }
  const offsets = new Map<number, { off: number; gen: number }>();
  for (const ref of refs) {
    const obj = ctx.lookup(ref);
    if (!obj) continue;
    const b = serializeObject(ref, obj, ctx, c);
    offsets.set(ref.objectNumber, { off: pos, gen: ref.generationNumber });
    parts.push(b);
    pos += b.length;
  }
  let size = Math.max(prev.size, ctx.largestObjectNumber + 1);
  const trailer = trailerEntries(ctx);
  if (!prev.stream) {
    const nums = [...offsets.keys()].sort((a, b) => a - b);
    let xref = 'xref\n';
    for (const [first, count] of runs(nums)) {
      xref += `${first} ${count}\n`;
      for (let n = first; n < first + count; n++) {
        const e = offsets.get(n)!;
        xref += `${pad(e.off, 10)} ${pad(e.gen, 5)} n \n`;
      }
    }
    const td = dictOf(ctx, { Size: size, ...trailer, Prev: prev.offset });
    parts.push(latin1(xref + 'trailer\n' + td.toString() + `\nstartxref\n${pos}\n%%EOF\n`));
    return join(parts);
  }
  // Xref stream (the original used one): the stream lists itself too.
  const self = size;
  size = self + 1;
  offsets.set(self, { off: pos, gen: 0 });
  const nums = [...offsets.keys()].sort((a, b) => a - b);
  const rs = runs(nums);
  const data = new Uint8Array(nums.length * 7);
  nums.forEach((n, i) => {
    const { off, gen } = offsets.get(n)!;
    const o = i * 7;
    data[o] = 1;
    data[o + 1] = (off >>> 24) & 0xff;
    data[o + 2] = (off >>> 16) & 0xff;
    data[o + 3] = (off >>> 8) & 0xff;
    data[o + 4] = off & 0xff;
    data[o + 5] = (gen >>> 8) & 0xff;
    data[o + 6] = gen & 0xff;
  });
  const dict = dictOf(ctx, { Type: PDFName.of('XRef'), Size: size, W: [1, 4, 2], Index: rs.flat(), ...trailer, Prev: prev.offset });
  // Xref streams are never encrypted.
  const xs = serializeObject(PDFRef.of(self, 0), PDFRawStream.of(dict, data), ctx, null);
  parts.push(xs, latin1(`startxref\n${pos}\n%%EOF\n`));
  return join(parts);
}

/** Write every object of the context as a new, complete (encrypted) file. */
export function writeFull(original: Uint8Array, ctx: PDFContext, c: Crypto | null): Uint8Array {
  const version = /%PDF-(\d\.\d)/.exec(new TextDecoder('latin1').decode(original.subarray(0, 1024)))?.[1] ?? '1.7';
  const parts: Uint8Array[] = [latin1(`%PDF-${version}\n%âãÏÓ\n`)];
  let pos = parts[0].length;
  const offsets = new Map<number, { off: number; gen: number }>();
  for (const [ref, obj] of ctx.enumerateIndirectObjects()) {
    const b = serializeObject(ref, obj, ctx, c);
    offsets.set(ref.objectNumber, { off: pos, gen: ref.generationNumber });
    parts.push(b);
    pos += b.length;
  }
  const size = ctx.largestObjectNumber + 1;
  let xref = `xref\n0 ${size}\n0000000000 65535 f \n`;
  for (let n = 1; n < size; n++) {
    const e = offsets.get(n);
    xref += e ? `${pad(e.off, 10)} ${pad(e.gen, 5)} n \n` : '0000000000 00000 f \n';
  }
  const td = dictOf(ctx, { Size: size, ...trailerEntries(ctx) });
  parts.push(latin1(xref + 'trailer\n' + td.toString() + `\nstartxref\n${pos}\n%%EOF\n`));
  return join(parts);
}
