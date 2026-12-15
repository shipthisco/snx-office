/**
 * Test-only helpers: Node file/process access without @types/node (not installed). Import only from *.test.ts.
 */
interface NodeFs {
  readFileSync(path: string): Uint8Array;
  writeFileSync(path: string, data: Uint8Array | string): void;
  mkdirSync(path: string, opts?: { recursive?: boolean }): void;
  existsSync(path: string): boolean;
}
interface NodeCp {
  execFileSync(file: string, args: string[], opts: { encoding: 'utf8' }): string;
}

const FS = 'node:fs';
const CP = 'node:child_process';
const fs = (await import(/* @vite-ignore */ FS)) as NodeFs;
const cp = (await import(/* @vite-ignore */ CP)) as NodeCp;

const proc = (globalThis as { process?: { cwd(): string; env: Record<string, string | undefined> } }).process!;
const ROOT = proc.cwd();

export function fixture(name: string): Uint8Array {
  return new Uint8Array(fs.readFileSync(`${ROOT}/fixtures/${name}`));
}

// CI sets SNX_PYTHON to an interpreter with python-docx/openpyxl; locally the fixtures venv is used.
const PY = proc.env['SNX_PYTHON'] ?? `${ROOT}/.venv-fixtures/bin/python`;
const OUT = proc.env['SNX_SCRATCH'] ?? '/tmp/snx-docx-tests';

/** Write bytes to the scratch dir and open them with python-docx. Returns its output, or null if no venv. */
export function pythonDocxOpens(bytes: Uint8Array, name: string): string | null {
  if (!proc.env['SNX_PYTHON'] && !fs.existsSync(PY)) return null;
  fs.mkdirSync(OUT, { recursive: true });
  const file = `${OUT}/${name}`;
  fs.writeFileSync(file, bytes);
  const script = 'import sys, docx; d = docx.Document(sys.argv[1]); print(len(d.paragraphs), len(d.tables))';
  return cp.execFileSync(PY, ['-c', script, file], { encoding: 'utf8' }).trim();
}

export function writeScratch(name: string, bytes: Uint8Array): string {
  fs.mkdirSync(OUT, { recursive: true });
  fs.writeFileSync(`${OUT}/${name}`, bytes);
  return `${OUT}/${name}`;
}
