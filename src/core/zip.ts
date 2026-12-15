import { unzipSync, zipSync, strFromU8, strToU8, type Zippable } from 'fflate';

/** An OOXML package: path -> bytes. Paths have no leading slash. */
export class OpcPackage {
  constructor(public files: Map<string, Uint8Array> = new Map()) {}

  static read(data: ArrayBuffer | Uint8Array): OpcPackage {
    const u8 = data instanceof Uint8Array ? data : new Uint8Array(data);
    const out = unzipSync(u8);
    return new OpcPackage(new Map(Object.entries(out)));
  }

  has(path: string): boolean {
    return this.files.has(norm(path));
  }
  text(path: string): string | null {
    const f = this.files.get(norm(path));
    return f ? strFromU8(f) : null;
  }
  bytes(path: string): Uint8Array | null {
    return this.files.get(norm(path)) ?? null;
  }
  setText(path: string, text: string): void {
    this.files.set(norm(path), strToU8(text));
  }
  setBytes(path: string, bytes: Uint8Array): void {
    this.files.set(norm(path), bytes);
  }
  delete(path: string): void {
    this.files.delete(norm(path));
  }
  paths(): string[] {
    return [...this.files.keys()];
  }

  write(): Uint8Array {
    const z: Zippable = {};
    // [Content_Types].xml first, as Office expects.
    const order = this.paths().sort((a, b) => (a === '[Content_Types].xml' ? -1 : b === '[Content_Types].xml' ? 1 : 0));
    for (const p of order) z[p] = [this.files.get(p)!, { level: isCompressed(p) ? 0 : 6 }];
    return zipSync(z);
  }
}

function norm(p: string): string {
  return p.replace(/^\/+/, '');
}
function isCompressed(p: string): boolean {
  return /\.(png|jpe?g|gif|zip)$/i.test(p);
}

/** Resolve a relationship target relative to the part that owns the .rels file. */
export function resolveTarget(fromPart: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const base = fromPart.split('/').slice(0, -1);
  for (const seg of target.split('/')) {
    if (seg === '..') base.pop();
    else if (seg !== '.') base.push(seg);
  }
  return base.join('/');
}

export function relsPathFor(part: string): string {
  const i = part.lastIndexOf('/');
  return `${part.slice(0, i + 1)}_rels/${part.slice(i + 1)}.rels`;
}
