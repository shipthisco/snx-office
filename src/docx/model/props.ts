/** Property helpers: structural equality, merging (style cascade) and patching (edits). */
import type { Fonts, ParaProps, RunProps } from './types';

/** Structural equality for plain JSON-like values (props, inlines). */
export function deepEqual(a: unknown, b: unknown): boolean {
  if (a === b) return true;
  if (typeof a !== 'object' || typeof b !== 'object' || a === null || b === null) return false;
  if (Array.isArray(a)) {
    if (!Array.isArray(b) || a.length !== b.length) return false;
    for (let i = 0; i < a.length; i++) if (!deepEqual(a[i], b[i])) return false;
    return true;
  }
  if (Array.isArray(b)) return false;
  const ra = a as Record<string, unknown>;
  const rb = b as Record<string, unknown>;
  let na = 0;
  for (const k in ra) {
    if (ra[k] === undefined) continue;
    na++;
    if (!deepEqual(ra[k], rb[k])) return false;
  }
  let nb = 0;
  for (const k in rb) if (rb[k] !== undefined) nb++;
  return na === nb;
}

/** Remove undefined keys (and empty objects) so equal props compare and serialise identically. */
export function compact<T extends object>(o: T): T {
  const out: Record<string, unknown> = {};
  for (const [k, v] of Object.entries(o)) {
    if (v === undefined) continue;
    out[k] = v;
  }
  return out as T;
}

/** Keys of nested objects that merge per sub-key in the cascade. */
const NESTED_RUN = new Set(['lang']);

/** Per-slot font merge: an explicit name at a higher level cancels a theme reference from a lower level. */
const FONT_SLOTS: [keyof Fonts, keyof Fonts][] = [['ascii', 'asciiTheme'], ['hAnsi', 'hAnsiTheme'], ['eastAsia', 'eastAsiaTheme'], ['cs', 'cstheme']];
function mergeFonts(base: Fonts | undefined, over: Fonts): Fonts {
  const out: Fonts = { ...base };
  for (const [name, theme] of FONT_SLOTS) {
    if (over[theme] !== undefined) {
      out[theme] = over[theme];
      if (over[name] !== undefined) out[name] = over[name];
    } else if (over[name] !== undefined) {
      out[name] = over[name];
      delete out[theme];
    }
  }
  if (over.hint !== undefined) out.hint = over.hint;
  return out;
}
const NESTED_PARA = new Set(['ind', 'spacing', 'numPr', 'borders']);

function mergeInto(base: Record<string, unknown>, over: Record<string, unknown>, nested: Set<string>): void {
  for (const k in over) {
    const v = over[k];
    if (v === undefined || k === 'extras') continue;
    if (nested.has(k) && base[k] && typeof v === 'object') base[k] = { ...(base[k] as object), ...(v as object) };
    else base[k] = v;
  }
}

/** Cascade run props: later wins, rFonts/lang merge per attribute. Returns a new object. */
export function mergeRunProps(...layers: (RunProps | undefined)[]): RunProps {
  const out: Record<string, unknown> = {};
  for (const l of layers) {
    if (!l) continue;
    const fonts = out['rFonts'] as Fonts | undefined;
    mergeInto(out, l as Record<string, unknown>, NESTED_RUN);
    if (l.rFonts) out['rFonts'] = mergeFonts(fonts, l.rFonts);
  }
  return out as RunProps;
}

/** Cascade paragraph props: ind/spacing/numPr/borders merge per key; tabs accumulate (with 'clear'). */
export function mergeParaProps(...layers: (ParaProps | undefined)[]): ParaProps {
  const out: Record<string, unknown> = {};
  let tabs: ParaProps['tabs'];
  for (const l of layers) {
    if (!l) continue;
    mergeInto(out, l as Record<string, unknown>, NESTED_PARA);
    if (l.tabs) tabs = mergeTabs(tabs, l.tabs);
    if (l.rPr) out['rPr'] = mergeRunProps(out['rPr'] as RunProps | undefined, l.rPr);
  }
  if (tabs) out['tabs'] = tabs;
  else delete out['tabs'];
  return out as ParaProps;
}

function mergeTabs(base: ParaProps['tabs'], over: NonNullable<ParaProps['tabs']>): NonNullable<ParaProps['tabs']> {
  const m = new Map<number, NonNullable<ParaProps['tabs']>[number]>();
  for (const t of base ?? []) m.set(t.pos, t);
  for (const t of over) {
    if (t.val === 'clear') m.delete(t.pos);
    else m.set(t.pos, t);
  }
  return [...m.values()].sort((a, b) => a.pos - b.pos);
}

/**
 * A patch: keys set to a value replace, keys set to `null` delete. Used by setRunProps / setParaProps ops so
 * that an inverse patch can restore "unset".
 */
export type Patch<T> = { [K in keyof T]?: T[K] | null };

export function applyPatch<T extends object>(base: T | undefined, patch: Patch<T>): T {
  const out: Record<string, unknown> = { ...(base ?? {}) };
  for (const k in patch) {
    const v = (patch as Record<string, unknown>)[k];
    if (v === undefined) continue;
    if (v === null) delete out[k];
    else out[k] = v;
  }
  return out as T;
}

/** The patch that undoes `patch` when applied after it, given the value before. */
export function inversePatch<T extends object>(before: T | undefined, patch: Patch<T>): Patch<T> {
  const inv: Record<string, unknown> = {};
  const b = (before ?? {}) as Record<string, unknown>;
  for (const k in patch) {
    if ((patch as Record<string, unknown>)[k] === undefined) continue;
    inv[k] = k in b && b[k] !== undefined ? b[k] : null;
  }
  return inv as Patch<T>;
}

/** True when applying the patch would not change anything. */
export function patchIsNoop<T extends object>(base: T | undefined, patch: Patch<T>): boolean {
  const b = (base ?? {}) as Record<string, unknown>;
  for (const k in patch) {
    const v = (patch as Record<string, unknown>)[k];
    if (v === undefined) continue;
    if (v === null ? b[k] !== undefined : !deepEqual(b[k], v)) return false;
  }
  return true;
}
