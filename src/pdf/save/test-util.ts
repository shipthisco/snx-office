/** Test-only: read fixtures without @types/node (not installed). Imported only by *.test.ts. */
interface NodeFs {
  readFileSync(path: string): Uint8Array;
}
const FS_MODULE = 'node:fs';
const fs = (await import(/* @vite-ignore */ FS_MODULE)) as NodeFs;
const here = (import.meta as { dirname?: string }).dirname;
const proc = (globalThis as { process?: { cwd(): string } }).process;
const dir = here ? here + '/../../../fixtures/' : proc!.cwd() + '/fixtures/';

export function fixture(name: string): Uint8Array {
  return new Uint8Array(fs.readFileSync(dir + name));
}

/** Small test PDFs kept next to the save code (encrypted, outlines, existing annotations). */
export function testdata(name: string): Uint8Array {
  const d = here ? here + '/testdata/' : proc!.cwd() + '/src/pdf/save/testdata/';
  return new Uint8Array(fs.readFileSync(d + name));
}
