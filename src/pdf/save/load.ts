/**
 * Load a PDF into pdf-lib, decrypting it when it is encrypted. pdf-lib cannot decrypt, so it parses
 * with ignoreEncryption and we finish the job:
 *  - every string of every top-level object is decrypted in place (strings are small; field names,
 *    dates and values must be readable for form filling),
 *  - object streams (which pdf-lib could not unpack while encrypted) are decrypted and unpacked,
 *  - other streams stay encrypted in memory unless `decryptStreams` (merge sources, whose objects
 *    are copied under new numbers); their bytes are remembered in `cipher` so the writer can emit
 *    them unchanged under their original object number.
 */
import {
  PDFArray,
  PDFDict,
  PDFDocument,
  PDFHexString,
  PDFInvalidObject,
  PDFName,
  PDFNumber,
  PDFObjectParser,
  PDFRawStream,
  PDFRef,
  PDFString,
  decodePDFRawStream,
  type PDFContext,
  type PDFObject,
} from 'pdf-lib';
import { SecurityHandler, firstId } from './security';

export interface LoadedPdf {
  doc: PDFDocument;
  /** Null for unencrypted files. */
  crypt: SecurityHandler | null;
  /** Stream contents that are still the file's original ciphertext. */
  cipher: WeakSet<Uint8Array>;
  encryptRef: PDFRef | null;
}

const toHex = (b: Uint8Array) => {
  let s = '';
  for (let i = 0; i < b.length; i++) s += (b[i] < 16 ? '0' : '') + b[i].toString(16);
  return s;
};

/** Apply `fn` to every string inside `obj` (recursing through dicts and arrays, not refs). */
export function mapStrings(obj: PDFObject, fn: (b: Uint8Array) => Uint8Array): void {
  if (obj instanceof PDFDict) {
    for (const [k, v] of obj.entries()) {
      if (v instanceof PDFString || v instanceof PDFHexString) obj.set(k, PDFHexString.of(toHex(fn(v.asBytes()))));
      else if (v instanceof PDFDict || v instanceof PDFArray) mapStrings(v, fn);
    }
  } else if (obj instanceof PDFArray) {
    for (let i = 0; i < obj.size(); i++) {
      const v = obj.get(i);
      if (v instanceof PDFString || v instanceof PDFHexString) obj.set(i, PDFHexString.of(toHex(fn(v.asBytes()))));
      else if (v instanceof PDFDict || v instanceof PDFArray) mapStrings(v, fn);
    }
  } else if (obj instanceof PDFRawStream) mapStrings(obj.dict, fn);
}

function invalidBytes(o: PDFInvalidObject): Uint8Array {
  const b = new Uint8Array(o.sizeInBytes());
  o.copyBytesInto(b, 0);
  return b;
}

/** Parse the objects of a decrypted object stream into the context (objects already present win). */
function unpackObjectStream(ctx: PDFContext, stream: PDFRawStream): void {
  const data = decodePDFRawStream(stream).decode();
  const n = stream.dict.lookup(PDFName.of('N'));
  const first = stream.dict.lookup(PDFName.of('First'));
  if (!(n instanceof PDFNumber) || !(first instanceof PDFNumber)) return;
  const head = new TextDecoder('latin1').decode(data.subarray(0, first.asNumber()));
  const nums = head.trim().split(/\s+/).map(Number);
  for (let i = 0; i < n.asNumber() && i * 2 + 1 < nums.length; i++) {
    const ref = PDFRef.of(nums[i * 2], 0);
    if (ctx.lookup(ref) !== undefined) continue;
    try {
      const obj = PDFObjectParser.forBytes(data.subarray(first.asNumber() + nums[i * 2 + 1]), ctx).parseObject();
      ctx.assign(ref, obj);
    } catch {
      /* skip unreadable member */
    }
  }
}

export async function loadPdf(bytes: Uint8Array, password: string | undefined, decryptStreams: boolean): Promise<LoadedPdf> {
  const doc = await PDFDocument.load(bytes, { ignoreEncryption: true, updateMetadata: false, throwOnInvalidObject: false });
  const cipher = new WeakSet<Uint8Array>();
  if (!doc.isEncrypted) return { doc, crypt: null, cipher, encryptRef: null };
  const ctx = doc.context;
  const encRaw = ctx.trailerInfo.Encrypt;
  const encryptRef = encRaw instanceof PDFRef ? encRaw : null;
  const enc = ctx.lookup(encRaw as PDFObject);
  if (!(enc instanceof PDFDict)) throw new Error('Damaged encryption dictionary.');
  const crypt = await SecurityHandler.open(enc, firstId(ctx), password ?? '');
  const objStms: [PDFRef, PDFRawStream][] = [];
  for (const [ref, obj] of ctx.enumerateIndirectObjects()) {
    if (encryptRef && ref === encryptRef) continue;
    const num = ref.objectNumber;
    const gen = ref.generationNumber;
    let o: PDFObject = obj;
    if (o instanceof PDFInvalidObject) {
      // Typically an object stream pdf-lib failed to unpack because its contents were encrypted.
      try {
        o = PDFObjectParser.forBytes(invalidBytes(o), ctx).parseObject();
      } catch {
        continue;
      }
      if (!(o instanceof PDFRawStream)) continue;
      ctx.assign(ref, o);
    }
    mapStrings(o, (b) => crypt.decryptString(b, num, gen));
    if (!(o instanceof PDFRawStream) || crypt.skipsStream(o.dict)) continue;
    const isObjStm = o.dict.lookup(PDFName.of('Type')) === PDFName.of('ObjStm');
    if (isObjStm || decryptStreams) {
      const plain = PDFRawStream.of(o.dict, crypt.decryptStream(o.contents, num, gen));
      if (isObjStm) objStms.push([ref, plain]);
      else ctx.assign(ref, plain);
    } else cipher.add(o.contents);
  }
  for (const [ref, s] of objStms) {
    ctx.delete(ref);
    try {
      unpackObjectStream(ctx, s);
    } catch {
      /* damaged object stream: its objects stay missing, as in other readers */
    }
  }
  // The catalog itself may have lived in an object stream.
  if (objStms.length) {
    const root = ctx.lookup(ctx.trailerInfo.Root as PDFObject);
    if (root instanceof PDFDict) (doc as unknown as { catalog: PDFDict }).catalog = root;
  }
  return { doc, crypt, cipher, encryptRef };
}
