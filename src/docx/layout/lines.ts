/**
 * Line breaking: greedy fill over measured tokens with break opportunities at spaces, after hyphens, around CJK
 * characters and objects. Handles tab stops (left/center/right/decimal, default stops, the implicit stop at a
 * hanging indent), list labels, explicit breaks, alignment and justification, and Word's line spacing rules.
 */
import type { TabStop } from '../model';
import type { FontSpec, Frag, Line } from './types';
import type { Measurer } from './measure';
import { splitToken, type Token } from './tokens';
import { BC, resolveLevels, textClass, visualOrder } from './bidi';
import { lineRoom, type Band } from './floats';

export interface LineOpts {
  /** Column (text area) width, px. */
  colWidth: number;
  indLeft: number;
  indRight: number;
  /** First line offset relative to indLeft (negative = hanging), px. */
  firstLine: number;
  jc: string;
  /** Custom tab stops (positions in px from the column's left edge), sorted. */
  tabs: { pos: number; val: TabStop['val']; leader?: string }[];
  defaultTab: number;
  line: number;
  lineRule: 'auto' | 'exact' | 'atLeast';
  /** Font of the paragraph mark (height of empty lines). */
  markFont: FontSpec;
  /** Paragraph length (end offset of the last line). */
  length: number;
  /**
   * Bidi processing: 1 = right-to-left paragraph (lines are broken in mirrored coordinates), 0 = left-to-right
   * paragraph with right-to-left text, undefined = no right-to-left text (fast path).
   */
  bidi?: 0 | 1;
  /** Areas beside floating pictures that text keeps out of (relative to the paragraph top / column left). */
  bands?: Band[];
}

const EPS = 0.01;

/** Break tokens into lines. `tokens` may be mutated (long words split). */
export function breakLines(tokens: Token[], o: LineOpts, m: Measurer): Line[] {
  const lines: Line[] = [];
  const n0 = tokens.length;
  if (n0 === 0) return [finishLine([], [], [], o, o.indLeft + o.firstLine, true, undefined, 0, o.length)];
  let i = 0;
  let first = true;
  let yAcc = 0;
  while (i < tokens.length) {
    let left = o.indLeft + (first ? o.firstLine : 0);
    let right = Math.max(left + 1, o.colWidth - o.indRight);
    let down = 0;
    if (o.bands?.length) {
      const est = lines.length ? lines[lines.length - 1].height : o.markFont.lineHeight;
      const room = lineRoom(o.bands, yAcc, est, left, right);
      left = room.left;
      right = Math.max(left + 1, room.right);
      down = room.down;
    }
    const xs: number[] = [];
    const ws: number[] = [];
    let x = left;
    let j = i;
    let breakAt = -1;
    let brk: Line['brk'];
    for (; j < tokens.length; j++) {
      const t = tokens[j];
      if (t.kind === 'break') {
        xs.push(x);
        ws.push(0);
        brk = t.brk;
        j++;
        break;
      }
      if (t.kind === 'tab') {
        const w = tabWidth(tokens, j, x, left, right, o, m);
        xs.push(x);
        ws.push(w);
        x += w;
        breakAt = j + 1;
        continue;
      }
      if (t.kind === 'space') {
        xs.push(x);
        ws.push(t.w);
        x += t.w;
        breakAt = j + 1;
        continue;
      }
      if (t.kind === 'label') {
        if (t.jc === 'right') x -= t.w;
        else if (t.jc === 'center') x -= t.w / 2;
        xs.push(x);
        ws.push(t.w);
        x += t.w;
        continue;
      }
      if (j > i && !t.glue) breakAt = j;
      if (x + t.w > right + EPS) {
        if (breakAt > i && breakAt <= j) {
          j = breakAt;
          xs.length = ws.length = j - i;
          break;
        }
        if (t.kind === 'text' && t.text.length > 1) {
          const k = fitChars(t, right - x, m);
          if (k > 0 || j === i || onlyLabel(tokens, i, j)) {
            const [a, b] = splitToken(t, Math.max(1, k), m);
            a.brkAfter = false;
            tokens.splice(j, 1, a, b);
            xs.push(x);
            ws.push(a.w);
            x += a.w;
            j++;
            break;
          }
          if (j > i) break;
        } else if (j > i && !onlyLabel(tokens, i, j)) {
          break;
        }
      }
      xs.push(x);
      ws.push(t.w);
      x += t.w;
    }
    const lineToks = tokens.slice(i, j);
    const atEnd = j >= tokens.length;
    const start = lineToks.length ? lineToks[0].start : o.length;
    const end = atEnd ? o.length : tokens[j].start;
    const ln = finishLine(lineToks, xs, ws, o, left, atEnd && !brk, brk, start, end, right);
    if (down > 0) {
      // Moved below a float: the line keeps its text at the bottom of a taller box.
      ln.height += down;
      ln.baseline += down;
    }
    yAcc += ln.height;
    lines.push(ln);
    i = j;
    first = false;
    // A paragraph ending in a break gets an empty last line (Word shows the paragraph mark there).
    if (atEnd && brk) lines.push(finishLine([], [], [], o, o.indLeft, true, undefined, o.length, o.length, right));
  }
  return lines;
}

function onlyLabel(tokens: Token[], i: number, j: number): boolean {
  for (let k = i; k < j; k++) if (tokens[k].kind !== 'label' && tokens[k].kind !== 'tab') return false;
  return true;
}

/** Largest k such that the first k characters fit in `room`. */
function fitChars(t: Token, room: number, m: Measurer): number {
  let lo = 0;
  let hi = t.text.length;
  while (lo < hi) {
    const mid = (lo + hi + 1) >> 1;
    const w = m.width(t.font, t.text.slice(0, mid)) + t.letterSpacing * mid;
    if (w <= room + EPS) lo = mid;
    else hi = mid - 1;
  }
  return lo;
}

function tabWidth(tokens: Token[], j: number, x: number, left: number, right: number, o: LineOpts, m: Measurer): number {
  let stop: { pos: number; val: string; leader?: string } | undefined;
  for (const s of o.tabs) {
    if (s.val === 'bar') continue;
    if (s.pos > x + EPS) {
      stop = s;
      break;
    }
  }
  // A hanging indent acts as a tab stop for the text after a list label / first-line tab.
  const hang = o.indLeft;
  if (o.firstLine < 0 && x < hang - EPS && (!stop || stop.pos > hang)) stop = { pos: hang, val: 'left' };
  if (!stop) {
    const d = o.defaultTab > 0 ? o.defaultTab : 48;
    stop = { pos: (Math.floor((x + EPS) / d) + 1) * d, val: 'left' };
  }
  const t = tokens[j];
  t.leader = stop.leader;
  let w: number;
  const seg = (stopAtDecimal: boolean): number => {
    let s = 0;
    for (let k = j + 1; k < tokens.length; k++) {
      const u = tokens[k];
      if (u.kind === 'tab' || u.kind === 'break') break;
      if (stopAtDecimal && u.kind === 'text') {
        const d = u.text.search(/[.,]/);
        if (d >= 0) return s + m.width(u.font, u.text.slice(0, d));
      }
      s += u.w;
    }
    return s;
  };
  const val = stop.val === 'end' ? 'right' : stop.val === 'start' ? 'left' : stop.val;
  if (val === 'right') w = stop.pos - x - seg(false);
  else if (val === 'center') w = stop.pos - x - seg(false) / 2;
  else if (val === 'decimal') w = stop.pos - x - seg(true);
  else w = stop.pos - x;
  w = Math.max(0, w);
  if (x + w > right && x < right) w = Math.max(0, right - x);
  return w;
}

/** Assemble a Line: alignment, justification, fragments and vertical metrics. */
function finishLine(
  toks: Token[], xs: number[], ws: number[], o: LineOpts, left: number, last: boolean, brk: Line['brk'], start: number, end: number,
  right = o.colWidth - o.indRight
): Line {
  // Content right edge, ignoring trailing spaces / breaks.
  let lastContent = -1;
  for (let k = toks.length - 1; k >= 0; k--) {
    if (toks[k].kind !== 'space' && toks[k].kind !== 'break') {
      lastContent = k;
      break;
    }
  }
  const contentRight = lastContent >= 0 ? xs[lastContent] + ws[lastContent] : left;
  const width = contentRight - left;
  const avail = right - left;
  let dx = 0;
  let wordSpacing = 0;
  let justifyFrom = 0;
  const jc = o.jc;
  if (jc === 'center') dx = (avail - width) / 2;
  else if (jc === 'right') dx = avail - width;
  else if ((jc === 'both' && !last && !brk) || jc === 'distribute') {
    let lastTab = -1;
    for (let k = 0; k <= lastContent; k++) if (toks[k].kind === 'tab') lastTab = k;
    justifyFrom = lastTab + 1;
    let spaces = 0;
    for (let k = justifyFrom; k < lastContent; k++) if (toks[k].kind === 'space') spaces += toks[k].text.length;
    if (spaces > 0 && avail > width) wordSpacing = (avail - width) / spaces;
  }
  if (dx < 0) dx = 0;
  if (wordSpacing) {
    let extra = 0;
    for (let k = justifyFrom; k < toks.length; k++) {
      xs[k] += extra;
      if (toks[k].kind === 'space' && k < lastContent) {
        const add = toks[k].text.length * wordSpacing;
        ws[k] += add;
        extra += add;
      }
    }
  }

  // Bidi lines: tokens keep their logical order but get visual x positions.
  const levels = o.bidi !== undefined && toks.length ? bidiLevels(toks, o.bidi, lastContent + 1) : null;
  const vx = levels ? visualX(levels, xs, ws, dx, o) : null;

  // Fragments: merge adjacent text/space tokens with the same look (and bidi level).
  const frags: Frag[] = [];
  let cur: Frag | null = null;
  let curLevel = 0;
  for (let k = 0; k < toks.length; k++) {
    const t = toks[k];
    const x = vx ? vx[k] : xs[k] + dx;
    const w = ws[k];
    const level = levels ? levels[k] : 0;
    const rtl = level % 2 === 1;
    const isText = t.kind === 'text' || t.kind === 'space';
    const ws_ = isText && k >= justifyFrom && k < lastContent ? wordSpacing : 0;
    if (isText && cur && cur.kind === 'text' && curLevel === level && cur.font === t.font && cur.run === t.run && cur.href === t.href && cur.rev === t.rev && cur.theirs === t.theirs && cur.note === t.note && cur.shift === t.shift && cur.wordSpacing === ws_ && Math.abs(rtl ? x + w - cur.x : cur.x + cur.w - x) < 0.01) {
      cur.text += t.text;
      cur.w += w;
      cur.end = t.end;
      if (rtl) cur.x = x;
      continue;
    }
    const f: Frag = {
      kind: isText ? 'text' : (t.kind as Frag['kind']),
      x, w, start: t.start, end: t.end, text: t.text, font: t.font, run: t.run, shift: t.shift,
      wordSpacing: ws_, letterSpacing: t.letterSpacing,
    };
    if (t.img) f.img = t.img;
    if (t.h !== undefined) f.h = t.h;
    if (t.field) f.field = t.field;
    if (t.pageField) f.pageField = t.pageField;
    if (t.href !== undefined) f.href = t.href;
    if (t.rev) f.rev = t.rev;
    if (t.theirs !== undefined) f.theirs = t.theirs;
    if (t.note) f.note = t.note;
    if (t.leader && t.leader !== 'none') f.leader = t.leader;
    if (t.kind === 'break') f.w = 0;
    if (rtl) f.rtl = true;
    if (t.float) f.float = true;
    frags.push(f);
    cur = isText ? f : null;
    curLevel = level;
  }
  // ponytail: a hyphen shown at a wrap takes no room in the line, so it can sit in the margin
  if (!last && !brk && cur && cur.text.endsWith('\u00AD')) cur.text = cur.text.slice(0, -1) + '-';

  // Vertical metrics.
  let asc = 0;
  let desc = 0;
  let gap = 0;
  if (toks.length === 0) {
    const f = o.markFont;
    asc = f.ascent;
    desc = f.descent;
    gap = Math.max(0, f.lineHeight - f.ascent - f.descent);
  }
  let counted = 0;
  for (const t of toks) {
    if (t.float) continue;
    counted++;
    if (t.asc > asc) asc = t.asc;
    if (t.desc > desc) desc = t.desc;
    if (t.gap > gap) gap = t.gap;
  }
  if (!counted && toks.length) {
    // Only floating pictures: an empty line in the paragraph mark's font.
    const f = o.markFont;
    asc = f.ascent;
    desc = f.descent;
    gap = Math.max(0, f.lineHeight - f.ascent - f.descent);
  }
  const natural = asc + desc + gap;
  let height: number;
  let baseline: number;
  if (o.lineRule === 'exact') {
    height = o.line / 15;
    baseline = Math.max(0, height - desc - gap * (height / Math.max(1, natural)));
  } else if (o.lineRule === 'atLeast') {
    height = Math.max(natural, o.line / 15);
    baseline = height - desc - gap;
  } else {
    const mult = o.line > 0 ? o.line / 240 : 1;
    height = natural * mult;
    baseline = height - desc - gap;
    if (mult < 1) baseline = asc * mult;
  }
  const line: Line = { start, end, height, baseline, left: left + dx, right, width, frags, brk, last };
  if (o.bidi !== undefined) {
    line.bidi = o.bidi;
    if (o.bidi === 1) {
      // Mirrored back: the leading (caret start) edge is on the right.
      line.left = o.colWidth - (left + dx);
      line.right = o.colWidth - left;
    }
  }
  return line;
}

/** Bidi levels of a line's tokens (tabs and breaks are segment separators; trailing spaces take the base level). */
function bidiLevels(toks: Token[], base: 0 | 1, trailing: number): number[] {
  const cls = toks.map((t): BC => {
    if (t.kind === 'tab' || t.kind === 'break') return BC.S;
    if (t.kind === 'image') return BC.N;
    const c = t.kind === 'space' ? BC.N : textClass(t.text);
    // Neutral characters in a right-to-left run (w:rtl) read right to left.
    return c === BC.N && t.run.rtl && t.kind !== 'space' ? BC.R : c;
  });
  return resolveLevels(cls, base, trailing);
}

/** Physical x of each token from the visual order; right-to-left paragraphs map back from mirrored coordinates. */
function visualX(levels: number[], xs: number[], ws: number[], dx: number, o: LineOpts): number[] {
  const order = visualOrder(levels);
  let total = 0;
  for (const w of ws) total += w;
  let x = o.bidi === 1 ? o.colWidth - (xs[0] + dx) - total : xs[0] + dx;
  const out = new Array<number>(levels.length);
  for (const k of order) {
    out[k] = x;
    x += ws[k];
  }
  return out;
}
