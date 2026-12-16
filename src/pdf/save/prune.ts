/**
 * After pages are removed, nothing may keep pointing at them: bookmarks, named destinations and
 * link annotations that target a removed page would otherwise keep the dead page object alive and
 * make readers fail when followed. Bookmarks without children are removed; bookmarks with children
 * keep their place (and children) but lose the dead destination.
 */
import { PDFArray, PDFDict, PDFHexString, PDFName, PDFNumber, PDFRef, PDFString, type PDFDocument, type PDFObject, type PDFPage } from 'pdf-lib';

const N = (s: string) => PDFName.of(s);

export function pruneDestinations(doc: PDFDocument, removed: Set<PDFRef>, kept: PDFPage[]): void {
  if (!removed.size) return;
  const ctx = doc.context;
  const look = (o: PDFObject | undefined): PDFObject | undefined => (o instanceof PDFRef ? ctx.lookup(o) : o);

  // ---- named destinations
  const names = doc.catalog.lookupMaybe(N('Names'), PDFDict);
  const tree = names?.lookupMaybe(N('Dests'), PDFDict);
  const oldDests = doc.catalog.lookupMaybe(N('Dests'), PDFDict);
  const deadNames = new Set<string>();
  const pageOf = (dest: PDFObject | undefined): PDFRef | undefined => {
    let d = look(dest);
    if (d instanceof PDFDict) d = look(d.get(N('D')));
    if (d instanceof PDFArray) {
      const p = d.get(0);
      return p instanceof PDFRef ? p : undefined;
    }
    return undefined;
  };
  if (oldDests)
    for (const [k, v] of oldDests.entries()) {
      const p = pageOf(v);
      if (p && removed.has(p)) {
        deadNames.add(k.decodeText());
        oldDests.delete(k);
      }
    }
  const walkTree = (node: PDFDict, depth: number) => {
    if (depth > 32) return;
    const arr = node.lookupMaybe(N('Names'), PDFArray);
    if (arr)
      for (let i = arr.size() - 2; i >= 0; i -= 2) {
        const p = pageOf(arr.get(i + 1));
        if (p && removed.has(p)) {
          const key = arr.lookup(i);
          if (key instanceof PDFString || key instanceof PDFHexString) deadNames.add(key.decodeText());
          arr.remove(i + 1);
          arr.remove(i);
        }
      }
    const kids = node.lookupMaybe(N('Kids'), PDFArray);
    if (kids) for (let i = 0; i < kids.size(); i++) {
      const k = kids.lookup(i);
      if (k instanceof PDFDict) walkTree(k, depth + 1);
    }
  };
  if (tree) walkTree(tree, 0);

  const isDead = (dest: PDFObject | undefined): boolean => {
    const d = look(dest);
    if (d instanceof PDFName) return deadNames.has(d.decodeText());
    if (d instanceof PDFString || d instanceof PDFHexString) return deadNames.has(d.decodeText());
    const p = pageOf(d);
    return !!p && removed.has(p);
  };
  const deadAction = (holder: PDFDict): boolean => {
    if (isDead(holder.get(N('Dest')))) return true;
    const a = look(holder.get(N('A')));
    return a instanceof PDFDict && a.get(N('S'))?.toString() === '/GoTo' && isDead(a.get(N('D')));
  };

  // ---- links on the remaining pages
  for (const page of kept) {
    const arr = page.node.Annots();
    if (!arr) continue;
    for (let i = 0; i < arr.size(); i++) {
      const a = look(arr.get(i));
      if (a instanceof PDFDict && a.get(N('Subtype'))?.toString() === '/Link' && deadAction(a)) {
        a.delete(N('Dest'));
        a.delete(N('A'));
      }
    }
  }

  // ---- outline
  const outlines = doc.catalog.lookupMaybe(N('Outlines'), PDFDict);
  if (!outlines) return;
  const prune = (parent: PDFDict, depth: number) => {
    if (depth > 64) return;
    const seen = new Set<PDFDict>();
    let ref = parent.get(N('First'));
    let prev: PDFObject | undefined;
    while (ref) {
      const item = look(ref);
      if (!(item instanceof PDFDict) || seen.has(item)) break;
      seen.add(item);
      const next = item.get(N('Next'));
      if (item.get(N('First'))) prune(item, depth + 1);
      if (deadAction(item)) {
        if (item.get(N('First'))) {
          item.delete(N('Dest'));
          item.delete(N('A'));
        } else {
          // Unlink the item.
          const p = look(prev);
          if (p instanceof PDFDict) {
            if (next) p.set(N('Next'), next);
            else p.delete(N('Next'));
          } else if (next) parent.set(N('First'), next);
          else parent.delete(N('First'));
          const nx = look(next);
          if (nx instanceof PDFDict) {
            if (prev) nx.set(N('Prev'), prev);
            else nx.delete(N('Prev'));
          } else if (prev) parent.set(N('Last'), prev);
          else parent.delete(N('Last'));
          ref = next;
          continue;
        }
      }
      prev = ref;
      ref = next;
    }
  };
  prune(outlines, 0);
  recount(outlines, look, true, 0);
}

/** Recompute /Count: open items count their visible descendants, closed ones store it negated. */
function recount(node: PDFDict, look: (o: PDFObject | undefined) => PDFObject | undefined, isRoot: boolean, depth: number): number {
  let visible = 0;
  let item = look(node.get(N('First')));
  const seen = new Set<PDFDict>();
  while (item instanceof PDFDict && !seen.has(item) && depth < 64) {
    seen.add(item);
    visible += 1 + recount(item, look, false, depth + 1);
    item = look(item.get(N('Next')));
  }
  const old = node.lookup(N('Count'));
  const open = isRoot || !(old instanceof PDFNumber) || old.asNumber() > 0;
  if (!node.get(N('First'))) {
    node.delete(N('Count'));
    return 0;
  }
  node.set(N('Count'), PDFNumber.of(open ? visible : -visible));
  return open ? visible : 0;
}
