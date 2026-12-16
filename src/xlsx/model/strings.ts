/**
 * Workbook string table. Cells store an integer id; plain strings are interned (deduplicated).
 * Ids of the file's sharedStrings.xml are kept positionally (id = sst index), so sheets that were never
 * loaded or edited can be written back verbatim and still point at the right strings.
 * Rich strings get their own id each and carry their runs.
 */
import type { RichRun } from './types';

export class StringTable {
  private list: string[] = [];
  private rich: (RichRun[] | undefined)[] = [];
  private index = new Map<string, number>();

  get size(): number {
    return this.list.length;
  }

  /** Id for a plain string, adding it when new. */
  intern(s: string): number {
    let id = this.index.get(s);
    if (id === undefined) {
      id = this.list.length;
      this.list.push(s);
      this.index.set(s, id);
    }
    return id;
  }

  /** Append a rich string (never deduplicated). */
  addRich(runs: RichRun[]): number {
    const id = this.list.length;
    let text = '';
    for (const r of runs) text += r.text;
    this.list.push(text);
    this.rich[id] = runs;
    return id;
  }

  /** Append a string positionally (used when reading sharedStrings.xml). */
  push(s: string, runs?: RichRun[]): number {
    const id = this.list.length;
    this.list.push(s);
    if (runs) this.rich[id] = runs;
    else if (!this.index.has(s)) this.index.set(s, id);
    return id;
  }

  get(id: number): string {
    return this.list[id] ?? '';
  }

  runs(id: number): RichRun[] | undefined {
    return this.rich[id];
  }

  isRich(id: number): boolean {
    return this.rich[id] !== undefined;
  }

  /** Iterate every entry in id order (writer). */
  forEach(fn: (text: string, runs: RichRun[] | undefined, id: number) => void): void {
    for (let i = 0; i < this.list.length; i++) fn(this.list[i]!, this.rich[i], i);
  }
}
