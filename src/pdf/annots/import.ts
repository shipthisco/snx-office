/**
 * Read annotations already in the file (pdf.js getAnnotations data) into our model, so they are
 * listed and can be selected, edited or deleted. Imported annotations start `pristine`: pdf.js keeps
 * painting their original appearance until the user touches them.
 */
import { NOTE_SIZE, normRect, rgbToHex, type Annot, type AnnotKind, type Rect } from './model';

/** Subset of pdf.js annotation data we read. */
export interface PdfjsAnnot {
  annotationType?: number;
  subtype?: string;
  id?: string;
  rect?: number[];
  color?: ArrayLike<number> | null;
  opacity?: number;
  borderStyle?: { width?: number };
  contentsObj?: { str?: string };
  titleObj?: { str?: string };
  creationDate?: string | null;
  modificationDate?: string | null;
  quadPoints?: ArrayLike<number> | null;
  inkLists?: ArrayLike<number>[];
  lineCoordinates?: number[];
  lineEndings?: string[];
  textContent?: string[];
  defaultAppearanceData?: { fontSize?: number; fontColor?: ArrayLike<number> };
  // Widgets
  fieldName?: string;
  fieldType?: string;
  fieldValue?: string | string[];
  exportValue?: string;
  buttonValue?: string;
  checkBox?: boolean;
  radioButton?: boolean;
  pushButton?: boolean;
  options?: { exportValue: string; displayValue: string }[];
  combo?: boolean;
  multiSelect?: boolean;
  multiLine?: boolean;
  maxLen?: number;
  readOnly?: boolean;
  hidden?: boolean;
  password?: boolean;
  comb?: boolean;
  textAlignment?: number | null;
  backgroundColor?: ArrayLike<number> | null;
  borderColor?: ArrayLike<number> | null;
  hasOwnCanvas?: boolean;
  /** False when the annotation has no normal appearance stream. */
  hasAppearance?: boolean;
  url?: string;
  unsafeUrl?: string;
  dest?: string | unknown[];
}

const KIND: Record<string, AnnotKind> = {
  Highlight: 'highlight',
  Underline: 'underline',
  StrikeOut: 'strikeout',
  Ink: 'ink',
  FreeText: 'freetext',
  Text: 'note',
  Square: 'rect',
  Circle: 'ellipse',
  Line: 'line',
  Stamp: 'stamp',
};

/** "D:20261215093000+01'00'" → ISO string ("" if unparsable). */
export function pdfDateToIso(d: string | null | undefined): string {
  if (!d) return '';
  const m = /^D?:?(\d{4})(\d{2})?(\d{2})?(\d{2})?(\d{2})?(\d{2})?([Zz+-])?(\d{2})?'?(\d{2})?/.exec(d);
  if (!m) return '';
  const [, y, mo = '01', da = '01', hh = '00', mi = '00', ss = '00', tz, th = '00', tm = '00'] = m;
  const off = !tz || tz === 'Z' || tz === 'z' ? 'Z' : `${tz}${th}:${tm}`;
  const dt = new Date(`${y}-${mo}-${da}T${hh}:${mi}:${ss}${off}`);
  return Number.isNaN(dt.getTime()) ? '' : dt.toISOString();
}

function quadsOf(q: ArrayLike<number>): Rect[] {
  const out: Rect[] = [];
  for (let i = 0; i + 7 < q.length; i += 8) {
    const xs = [q[i], q[i + 2], q[i + 4], q[i + 6]];
    const ys = [q[i + 1], q[i + 3], q[i + 5], q[i + 7]];
    out.push([Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)]);
  }
  return out;
}

/** Convert one pdf.js annotation; null for kinds we do not handle (links, widgets, popups, …). */
export function importAnnot(d: PdfjsAnnot, pageKey: number): Annot | null {
  const kind = d.subtype ? KIND[d.subtype] : undefined;
  if (!kind || !d.id || !d.rect) return null;
  const rect = normRect(d.rect as Rect);
  const created = pdfDateToIso(d.creationDate) || pdfDateToIso(d.modificationDate);
  const a: Annot = {
    id: 'src-' + d.id,
    sourceId: d.id,
    pristine: true,
    kind,
    page: pageKey,
    rect,
    color: rgbToHex(d.color ?? (kind === 'freetext' ? d.defaultAppearanceData?.fontColor : null)),
    opacity: typeof d.opacity === 'number' ? d.opacity : 1,
    width: d.borderStyle?.width ?? 1,
    author: d.titleObj?.str ?? '',
    created,
    modified: pdfDateToIso(d.modificationDate) || created,
    contents: d.contentsObj?.str ?? '',
  };
  switch (kind) {
    case 'highlight':
    case 'underline':
    case 'strikeout':
      if (!d.quadPoints) a.quads = [rect];
      else a.quads = quadsOf(d.quadPoints);
      break;
    case 'ink':
      a.paths = (d.inkLists ?? []).map((l) => Array.from(l));
      if (!a.paths.length) a.locked = true;
      break;
    case 'line': {
      const c = d.lineCoordinates;
      a.line = c && c.length === 4 ? [c[0], c[1], c[2], c[3]] : [rect[0], rect[1], rect[2], rect[3]];
      if (d.lineEndings?.some((e) => /Arrow/.test(e))) a.kind = 'arrow';
      break;
    }
    case 'freetext':
      a.fontSize = d.defaultAppearanceData?.fontSize || 12;
      if (!a.contents && d.textContent) a.contents = d.textContent.join('\n');
      break;
    case 'note':
      a.rect = [rect[0], rect[3] - NOTE_SIZE, rect[0] + NOTE_SIZE, rect[3]];
      // pdf.js paints nothing for a note without /AP (many non-Acrobat tools write none): draw our icon.
      if (d.hasAppearance === false) {
        a.overlayPaint = true;
        if (!d.color || d.color.length < 3) a.color = '#facc15';
      }
      break;
    case 'stamp':
      // Original stamps usually carry an image appearance we cannot redraw: delete only.
      a.locked = true;
      break;
  }
  return a;
}

export function importPageAnnots(list: readonly PdfjsAnnot[], pageKey: number): Annot[] {
  const out: Annot[] = [];
  for (const d of list) {
    const a = importAnnot(d, pageKey);
    if (a) out.push(a);
  }
  return out;
}
