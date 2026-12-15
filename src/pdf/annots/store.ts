/**
 * Annotation store: per-page lists keyed by page entry key, plus an id index. Every mutation is
 * recorded on the shared UndoManager and announces only the pages it touched, so layers repaint
 * one page, never the document.
 */
import { Emitter } from '../../core/emitter';
import type { UndoManager } from '../../core/undo';
import { clone, normalize, type Annot } from './model';

export interface StoreEvents {
  /** Pages (entry keys) whose annotations changed; `hidden` when the set of hidden originals changed. */
  change: { pages: Set<number>; hidden: boolean };
}

export class AnnotStore {
  readonly events = new Emitter<StoreEvents>();
  private byPage = new Map<number, Annot[]>();
  private byId = new Map<string, Annot>();
  /** Original (file) annotations deleted by the user: sourceId → page key. */
  private deleted = new Map<string, number>();
  /** Pages whose imported annotations have been loaded. */
  private imported = new Set<number>();
  private readOnly = false;

  constructor(private undo: UndoManager, private onDirty: (delta: number) => void) {}

  setReadOnly(on: boolean): void {
    this.readOnly = on;
  }

  get(id: string): Annot | undefined {
    return this.byId.get(id);
  }

  onPage(key: number): readonly Annot[] {
    return this.byPage.get(key) ?? [];
  }

  all(): Annot[] {
    const out: Annot[] = [];
    for (const list of this.byPage.values()) out.push(...list);
    return out;
  }

  /** Our annotations and edited originals (what save must write). */
  authored(): Annot[] {
    return this.all().filter((a) => !a.pristine);
  }

  /** sourceIds of originals the canvas must no longer paint (deleted or edited), per page key. */
  hiddenSources(): Map<string, number> {
    const m = new Map(this.deleted);
    for (const a of this.byId.values()) if (a.sourceId && !a.pristine) m.set(a.sourceId, a.page);
    return m;
  }

  isImported(key: number): boolean {
    return this.imported.has(key);
  }

  /** Add originals read from the file (not undoable, not dirty). */
  importPage(key: number, list: Annot[]): void {
    if (this.imported.has(key)) return;
    this.imported.add(key);
    const known = new Set([...this.byId.values()].map((a) => a.sourceId).filter(Boolean));
    const fresh = list.filter((a) => a.sourceId && !known.has(a.sourceId) && !this.deleted.has(a.sourceId));
    if (!fresh.length) return;
    for (const a of fresh) this.insert(a);
    this.emit([key], false);
  }

  /** Group several mutations into one undo step. */
  transact(fn: () => void): void {
    this.undo.transact(fn);
  }

  add(a: Annot): void {
    if (this.readOnly) return;
    const c = normalize(clone(a));
    this.insert(c);
    this.record(
      () => this.removeRaw(c.id),
      () => this.insert(clone(c)),
      [c.page],
      false
    );
    this.emit([c.page], false);
  }

  remove(id: string): void {
    if (this.readOnly) return;
    const a = this.byId.get(id);
    if (!a) return;
    const before = clone(a);
    this.removeRaw(id);
    const src = before.sourceId;
    if (src) this.deleted.set(src, before.page);
    this.record(
      () => {
        if (src) this.deleted.delete(src);
        this.insert(clone(before));
      },
      () => {
        this.removeRaw(id);
        if (src) this.deleted.set(src, before.page);
      },
      [before.page],
      !!src
    );
    this.emit([before.page], !!src);
  }

  /** Replace an annotation with an edited copy. `mergeKey` merges rapid edits (typing) into one undo step. */
  update(next: Annot, mergeKey?: string): void {
    if (this.readOnly) return;
    const cur = this.byId.get(next.id);
    if (!cur) return;
    const before = clone(cur);
    const after = normalize(clone(next));
    after.pristine = false;
    after.modified = new Date().toISOString();
    this.replaceRaw(after);
    const hiddenChanged = !!before.pristine && !!before.sourceId;
    const pages = new Set([before.page, after.page]);
    this.record(
      () => this.replaceRaw(clone(before)),
      () => this.replaceRaw(clone(after)),
      [...pages],
      hiddenChanged,
      mergeKey
    );
    this.emit([...pages], hiddenChanged);
  }

  private record(undo: () => void, redo: () => void, pages: number[], hidden: boolean, mergeKey?: string): void {
    this.undo.push({
      undo: () => {
        undo();
        this.onDirty(-1);
        this.emit(pages, hidden);
      },
      redo: () => {
        redo();
        this.onDirty(1);
        this.emit(pages, hidden);
      },
      mergeKey,
    });
    this.onDirty(1);
  }

  private insert(a: Annot): void {
    this.byId.set(a.id, a);
    let list = this.byPage.get(a.page);
    if (!list) this.byPage.set(a.page, (list = []));
    list.push(a);
  }

  private removeRaw(id: string): void {
    const a = this.byId.get(id);
    if (!a) return;
    this.byId.delete(id);
    const list = this.byPage.get(a.page);
    if (list) {
      const i = list.findIndex((x) => x.id === id);
      if (i >= 0) list.splice(i, 1);
    }
  }

  private replaceRaw(a: Annot): void {
    const cur = this.byId.get(a.id);
    if (!cur) return this.insert(a);
    if (cur.page !== a.page) {
      this.removeRaw(a.id);
      this.insert(a);
      return;
    }
    const list = this.byPage.get(a.page)!;
    list[list.indexOf(cur)] = a;
    this.byId.set(a.id, a);
  }

  private emit(pages: number[], hidden: boolean): void {
    this.events.emit('change', { pages: new Set(pages), hidden });
  }
}
