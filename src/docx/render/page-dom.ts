/**
 * Draw one laid-out page as DOM: decorations (shading, borders), then one absolutely positioned div per line with
 * a span per fragment at its computed x. The browser never flows text, so what is drawn matches the layout, and
 * the text stays real text (selectable, searchable, accessible). Unchanged lines reuse their previous DOM.
 */
import type { Decor, Frag, Line, PageLayout, PlacedLine } from '../layout';
import type { PlacedFloat } from '../layout/floats';
import type { ImageStore } from './images';
import { NOTE_SEP } from '../layout/paginate';

export interface PageDomEnv {
  images: ImageStore;
  /** Total page count (for NUMPAGES). */
  numPages(): number;
  /** Pages in a section (for SECTIONPAGES). */
  sectionPages(section: number): number;
}

/** DOM of a rendered page's lines, keyed by Line object, for reuse on the next render of that page. */
export type LineCache = Map<Line, HTMLElement>;

const UNDERLINE: Record<string, string> = {
  single: 'solid',
  words: 'solid',
  double: 'double',
  thick: 'solid',
  dotted: 'dotted',
  dottedHeavy: 'dotted',
  dash: 'dashed',
  dashedHeavy: 'dashed',
  dashLong: 'dashed',
  dashLongHeavy: 'dashed',
  dotDash: 'dashed',
  dotDotDash: 'dashed',
  wave: 'wavy',
  wavyHeavy: 'wavy',
  wavyDouble: 'wavy',
};

function n(v: number): string {
  return Math.round(v * 100) / 100 + 'px';
}

function fragText(f: Frag, page: PageLayout, env: PageDomEnv): string {
  if (!f.pageField) return f.text;
  if (f.pageField === 'PAGE') return String(page.number);
  if (f.pageField === 'NUMPAGES') return String(env.numPages());
  return String(env.sectionPages(page.section));
}

/** Colour of a tracked change on a printed or exported page, as docx.css has it on screen; undefined for plain text. */
export const revColor = (f: Frag): string | undefined => (!f.rev ? undefined : f.theirs ? '6941c6' : f.rev === 'ins' ? '1d7a3a' : 'b42318');

function textStyle(f: Frag, baseline: number): string {
  const r = f.run;
  const font = f.font;
  const top = baseline - f.shift - font.drawAscent;
  let s = `left:${n(f.x)};top:${n(top)};font:${font.css};line-height:${n(font.drawAscent + font.drawDescent)};`;
  s += `color:#${r.color && r.color !== 'auto' ? r.color : '000000'};`;
  const deco: string[] = [];
  if (r.underline && UNDERLINE[r.underline] !== undefined) deco.push('underline');
  if (r.strike || r.dstrike) deco.push('line-through');
  if (deco.length) {
    s += `text-decoration-line:${deco.join(' ')};`;
    if (r.underline) s += `text-decoration-style:${r.dstrike ? 'double' : UNDERLINE[r.underline] ?? 'solid'};`;
    else if (r.dstrike) s += 'text-decoration-style:double;';
    if (r.underlineColor && r.underline) s += `text-decoration-color:#${r.underlineColor};`;
    if (r.underline && /thick|Heavy/.test(r.underline)) s += 'text-decoration-thickness:2px;';
    if (r.underline === 'words') s += 'text-decoration-skip-ink:auto;';
  }
  const bg = r.highlight ?? (r.shdFill ? '#' + r.shdFill : null);
  if (bg) s += `background:${bg};`;
  if (f.wordSpacing) s += `word-spacing:${n(f.wordSpacing)};`;
  if (f.letterSpacing) s += `letter-spacing:${n(f.letterSpacing)};`;
  if (font.scale !== 1) s += `transform:scaleX(${font.scale});transform-origin:0 0;`;
  // Right-to-left fragments hold their text in logical order; the browser lays it out right to left.
  if (f.rtl) s += 'direction:rtl;unicode-bidi:isolate;';
  return s;
}

function buildLine(d: Document, pl: PlacedLine, page: PageLayout, env: PageDomEnv): HTMLElement {
  const line = pl.line;
  const el = d.createElement('div');
  el.className = 'snx-docx-line';
  el.style.cssText = `left:${n(pl.x)};top:${n(pl.y)};width:${n(Math.max(1, line.right))};height:${n(line.height)};`;
  el.dataset['p'] = pl.pl.para.id;
  el.dataset['s'] = String(line.start);
  for (const f of line.frags) {
    switch (f.kind) {
      case 'text':
      case 'field':
      case 'label': {
        const text = fragText(f, page, env);
        if (!text) break;
        const span = d.createElement('span');
        span.className = 'snx-docx-t' + (f.href ? ' snx-docx-link' : '') + (f.rev ? ' snx-docx-' + f.rev : '') + (f.theirs ? ' snx-docx-theirs' : '');
        span.style.cssText = textStyle(f, line.baseline);
        if (f.href) span.dataset['href'] = f.href;
        span.textContent = text;
        el.append(span);
        break;
      }
      case 'tab':
        if (f.leader && f.w > 4) {
          const lead = d.createElement('span');
          lead.className = 'snx-docx-rule';
          const style = f.leader === 'dot' || f.leader === 'middleDot' ? 'dotted' : f.leader === 'hyphen' ? 'dashed' : 'solid';
          lead.style.cssText = `left:${n(f.x + 2)};top:${n(line.baseline - 1)};width:${n(f.w - 4)};border-bottom:1px ${style} #000;`;
          el.append(lead);
        }
        break;
      case 'image': {
        if (f.float) break;
        const h = f.h ?? 0;
        const url = env.images.url(f.img?.target);
        const top = line.baseline - h;
        if (url) {
          const img = d.createElement('img');
          img.className = 'snx-docx-img';
          img.decoding = 'async';
          img.draggable = false;
          img.alt = f.img?.descr ?? f.img?.name ?? '';
          img.src = url;
          img.style.cssText = `left:${n(f.x)};top:${n(top)};width:${n(f.w)};height:${n(h)};`;
          el.append(img);
        } else {
          const ph = d.createElement('span');
          ph.className = 'snx-docx-img-missing';
          ph.style.cssText = `left:${n(f.x)};top:${n(top)};width:${n(f.w)};height:${n(h)};`;
          ph.title = f.img?.descr ?? f.img?.name ?? '';
          el.append(ph);
        }
        break;
      }
      default:
        break;
    }
  }
  return el;
}

function hasPageField(l: Line): boolean {
  for (const f of l.frags) if (f.pageField) return true;
  return false;
}

function decorEl(d: Document, dec: Decor): HTMLElement {
  const el = d.createElement('div');
  if (dec.t === 'rect') {
    el.className = 'snx-docx-rect';
    el.style.cssText = `left:${n(dec.x)};top:${n(dec.y)};width:${n(dec.w)};height:${n(dec.h)};background:${dec.fill};`;
  } else {
    el.className = 'snx-docx-rule';
    const w = Math.max(1, dec.width);
    if (Math.abs(dec.y1 - dec.y2) < 0.01) {
      el.style.cssText = `left:${n(Math.min(dec.x1, dec.x2) - w / 2)};top:${n(dec.y1 - w / 2)};width:${n(Math.abs(dec.x2 - dec.x1) + w)};border-top:${n(w)} ${dec.style} ${dec.color};`;
    } else {
      el.style.cssText = `left:${n(dec.x1 - w / 2)};top:${n(Math.min(dec.y1, dec.y2))};height:${n(Math.abs(dec.y2 - dec.y1))};border-left:${n(w)} ${dec.style} ${dec.color};`;
    }
  }
  return el;
}

function flowInto(d: Document, frag: DocumentFragment, page: PageLayout, part: 'header' | 'footer' | 'notes', env: PageDomEnv): void {
  const hf = page[part];
  if (!hf) return;
  const box = d.createElement('div');
  box.className = part === 'notes' ? 'snx-docx-notes' : 'snx-docx-hf';
  box.dataset['part'] = part;
  let y = hf.y;
  if (part === 'notes') {
    // Separator rule: a third of the column, like Word's default.
    const rule = d.createElement('div');
    rule.className = 'snx-docx-rule';
    rule.style.cssText = `left:${n(page.left)};top:${n(hf.y + 7)};width:${n((page.right - page.left) / 3)};border-top:0.75px solid #000;`;
    frag.append(rule);
    y += NOTE_SEP;
  }
  box.style.cssText = `position:absolute;left:${n(page.left)};top:${n(y)};`;
  for (const dec of hf.flow.decor) box.append(decorEl(d, dec));
  for (const pl of hf.flow.lines) box.append(buildLine(d, pl, page, env));
  frag.append(box);
}

/**
 * Render `page` into `content` (replacing its children). Lines found in `prev` (same Line object, page without
 * page-number fields) are moved instead of rebuilt. Returns the cache for the next render.
 */
export function renderPageContent(page: PageLayout, content: HTMLElement, env: PageDomEnv, prev?: LineCache): LineCache {
  const d = content.ownerDocument;
  const cache: LineCache = new Map();
  const frag = d.createDocumentFragment();
  // Floating pictures behind the text first, the others after the text (on top).
  for (const f of page.floats ?? []) if (f.behind) frag.append(floatEl(d, f, env));
  flowInto(d, frag, page, 'header', env);
  flowInto(d, frag, page, 'footer', env);
  flowInto(d, frag, page, 'notes', env);
  for (const dec of page.decor) frag.append(decorEl(d, dec));
  for (const pl of page.lines) {
    let el = prev?.get(pl.line);
    if (el && !cache.has(pl.line) && !hasPageField(pl.line)) {
      el.style.left = n(pl.x);
      el.style.top = n(pl.y);
    } else el = buildLine(d, pl, page, env);
    cache.set(pl.line, el);
    frag.append(el);
  }
  for (const f of page.floats ?? []) if (!f.behind) frag.append(floatEl(d, f, env));
  content.replaceChildren(frag);
  return cache;
}

function floatEl(d: Document, f: PlacedFloat, env: PageDomEnv): HTMLElement {
  const url = env.images.url(f.img.target);
  const box = `left:${n(f.x)};top:${n(f.y)};width:${n(f.w)};height:${n(f.h)};`;
  if (!url) {
    const ph = d.createElement('span');
    ph.className = 'snx-docx-img-missing';
    ph.style.cssText = box;
    return ph;
  }
  const img = d.createElement('img');
  img.className = 'snx-docx-img snx-docx-float';
  img.decoding = 'async';
  img.draggable = false;
  img.alt = f.img.descr ?? f.img.name ?? '';
  img.src = url;
  img.style.cssText = box;
  return img;
}
