/**
 * Test-only helpers: Node file access without depending on @types/node (not installed).
 * Imported only by *.test.ts files.
 */
interface NodeFs {
  readFileSync(path: string): Uint8Array;
  writeFileSync(path: string, data: Uint8Array): void;
  mkdirSync(path: string, opts?: { recursive?: boolean }): void;
}

const FS_MODULE = 'node:fs';
const fs = (await import(/* @vite-ignore */ FS_MODULE)) as NodeFs;

const here = (import.meta as { dirname?: string }).dirname;
const proc = (globalThis as { process?: { cwd(): string; env: Record<string, string | undefined> } }).process;
const fixturesDir = here ? here + '/../../../fixtures/' : proc!.cwd() + '/fixtures/';

export function fixture(name: string): Uint8Array {
  return new Uint8Array(fs.readFileSync(fixturesDir + name));
}

/** Write `bytes` into $SNX_XLSX_OUT/name when that env var is set (manual validation with openpyxl). */
export function dump(name: string, bytes: Uint8Array): void {
  const out = proc?.env['SNX_XLSX_OUT'];
  if (!out) return;
  fs.mkdirSync(out, { recursive: true });
  fs.writeFileSync(out.replace(/\/$/, '') + '/' + name, bytes);
}
