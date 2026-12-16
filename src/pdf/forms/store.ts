/**
 * AcroForm field values, keyed by fully-qualified field name. Values start from what the file says
 * (seeded lazily the first time one of the field's widgets is shown) and every change is an undoable
 * command. Only changed fields are written on save.
 */
import { Emitter } from '../../core/emitter';
import type { UndoManager } from '../../core/undo';

export type FieldType = 'text' | 'checkbox' | 'radio' | 'combo' | 'list';
/** text: string; checkbox / radio: the "on" export name or 'Off'; combo / list: selected export values. */
export type FieldValue = string | string[];

export interface FieldChange {
  /** Fully qualified field name inside its source file. */
  name: string;
  /** Source document (0 / absent = the opened file; > 0 = a merged file). */
  src?: number;
  type: FieldType;
  value: FieldValue;
}

/** Store key of a field: its name for the opened file; merged files get their own namespace. */
export function fieldKey(src: number, name: string): string {
  return src ? `${src}\u0000${name}` : name;
}

export class FormStore {
  readonly events = new Emitter<{ change: { name: string } }>();
  private values = new Map<string, FieldValue>();
  private types = new Map<string, FieldType>();
  private initial = new Map<string, string>();
  /** Field name and source file of keys that are not plain names (fields of merged files). */
  private origin = new Map<string, { name: string; src: number }>();
  private readOnly = false;

  constructor(private undo: UndoManager, private onDirty: (delta: number) => void) {}

  setReadOnly(on: boolean): void {
    this.readOnly = on;
  }
  get isReadOnly(): boolean {
    return this.readOnly;
  }

  /** Seed a field from the file the first time it is seen. `name` is the store key (see keyOf). */
  seed(name: string, type: FieldType, value: FieldValue, origin?: { name: string; src: number }): void {
    if (this.values.has(name)) return;
    if (origin && origin.src) this.origin.set(name, origin);
    this.values.set(name, value);
    this.types.set(name, type);
    this.initial.set(name, JSON.stringify(value));
  }

  get(name: string): FieldValue | undefined {
    return this.values.get(name);
  }

  set(name: string, value: FieldValue, mergeKey?: string): void {
    if (this.readOnly) return;
    const before = this.values.get(name);
    if (JSON.stringify(before) === JSON.stringify(value)) return;
    this.values.set(name, value);
    const apply = (v: FieldValue | undefined) => {
      if (v === undefined) this.values.delete(name);
      else this.values.set(name, v);
      this.events.emit('change', { name });
    };
    this.undo.push({
      undo: () => {
        apply(before);
        this.onDirty(-1);
      },
      redo: () => {
        apply(value);
        this.onDirty(1);
      },
      mergeKey: mergeKey ? 'field:' + mergeKey : undefined,
    });
    this.onDirty(1);
    this.events.emit('change', { name });
  }

  /** Fields whose value differs from the file. */
  changes(): FieldChange[] {
    const out: FieldChange[] = [];
    for (const [name, v] of this.values) {
      if (JSON.stringify(v) === this.initial.get(name)) continue;
      const o = this.origin.get(name);
      out.push(o ? { name: o.name, src: o.src, type: this.types.get(name) ?? 'text', value: v } : { name, type: this.types.get(name) ?? 'text', value: v });
    }
    return out;
  }
}
