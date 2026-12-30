/**
 * Model → clean HTML, for the clipboard (text/html) and export('html'). Formatting is emitted as inline CSS from
 * the resolved (effective) properties so the result looks right when pasted into Word, Google Docs or e-mail.
 * Headings become <h1>–<h6>, list paragraphs become nested <ul>/<ol>, tables keep spans and borders.
 */
import type { Block, DocxDocument, Inline, Paragraph, Table } from '../model/types';
import { fileBlocks } from '../model/document';
import { StyleResolver, type ResolvedPara, type ResolvedRun } from '../model/styles';
import { ListLabeler, getLevel } from '../model/numbering';
import { emuToPx, twipsToPx, eighthPtToPx } from '../model/units';
import { resolveColor } from '../model/theme';
import { IMAGE_MIME } from './write-parts';

export interface HtmlExportOptions {
  /** Wrap in <!DOCTYPE html><html>…</html> with a title. */
  standalone?: boolean;
  title?: string;
  /** Embed images as data: URLs (default true). */
  images?: boolean;
}

const esc = (s: string): string => s.replace(/[&<>"]/g, (c) => (c === '&' ? '&amp;' : c === '<' ? '&lt;' : c === '>' ? '&gt;' : '&quot;'));

const LIST_STYLE: Record<string, string> = {
  decimal: 'decimal', decimalZero: 'decimal-leading-zero', lowerLetter: 'lower-alpha', upperLetter: 'upper-alpha',
  lowerRoman: 'lower-roman', upperRoman: 'upper-roman', bullet: 'disc',
};

interface Ctx {
  doc: DocxDocument;
  res: StyleResolver;
  labels: ListLabeler;
  images: boolean;
  tableStyle?: string;
}

/** Export a whole document. */
export function docToHtml(doc: DocxDocument, opts: HtmlExportOptions = {}): string {
  const file = { ...doc, body: { ...doc.body, blocks: fileBlocks(doc.body.blocks) } };
  const body = blocksToHtml(file, file.body.blocks, opts);
  if (!opts.standalone) return body;
  const title = esc(opts.title ?? 'Document');
  return `<!DOCTYPE html><html><head><meta charset="utf-8"><title>${title}</title>` +
    `<style>body{max-width:816px;margin:24px auto;font-family:Calibri,Carlito,Arial,sans-serif}table{border-collapse:collapse}p{margin:0}</style>` +
    `</head><body>${body}</body></html>`;
}

/** Export a block list (e.g. the copied selection). */
export function blocksToHtml(doc: DocxDocument, blocks: Block[], opts: HtmlExportOptions = {}): string {
  const res = new StyleResolver(doc);
  const ctx: Ctx = { doc, res, labels: new ListLabeler(doc, res), images: opts.images ?? true };
  return blocksHtml(ctx, blocks);
}

function blocksHtml(ctx: Ctx, blocks: Block[]): string {
  let s = '';
  // open list stack: [tag, ilvl]
  const lists: { tag: string; numId: number; ilvl: number }[] = [];
  const closeLists = (toDepth: number): void => {
    while (lists.length > toDepth) s += `</li></${lists.pop()!.tag}>`;
  };
  for (const b of blocks) {
    if (b.type === 'p') {
      const rp = ctx.res.paragraph(b.props, ctx.tableStyle ? { tableStyle: ctx.tableStyle } : undefined);
      if (rp.numId && rp.level) {
        const depth = rp.ilvl + 1;
        const fmt = rp.level.numFmt;
        const tag = fmt === 'bullet' ? 'ul' : 'ol';
        if (lists.length > depth) closeLists(depth);
        if (lists.length === depth && (lists[depth - 1].tag !== tag || lists[depth - 1].numId !== rp.numId)) closeLists(depth - 1);
        if (lists.length === depth) s += '</li><li>';
        while (lists.length < depth) {
          const lvl = getLevel(ctx.doc.numbering, rp.numId, lists.length) ?? rp.level;
          const t = lvl.numFmt === 'bullet' ? 'ul' : 'ol';
          const start = t === 'ol' && lists.length === depth - 1 ? ctx.labels.labelFor(b.id)?.value : undefined;
          s += `<${t} style="list-style-type:${LIST_STYLE[lvl.numFmt] ?? 'decimal'};margin:0"${start && start !== 1 ? ` start="${start}"` : ''}><li>`;
          lists.push({ tag: t, numId: rp.numId, ilvl: lists.length });
        }
        s += paragraphHtml(ctx, b, rp, true);
        continue;
      }
      closeLists(0);
      s += paragraphHtml(ctx, b, rp, false);
    } else {
      closeLists(0);
      if (b.type === 'tbl') s += tableHtml(ctx, b);
      else if (b.type === 'wrap') s += blocksHtml(ctx, b.blocks);
    }
  }
  closeLists(0);
  return s;
}

function headingLevel(rp: ResolvedPara): number {
  const m = /^Heading([1-6])$/.exec(rp.styleId);
  if (m) return Number(m[1]);
  if (rp.styleId === 'Title') return 1;
  return rp.outlineLvl != null && rp.outlineLvl < 6 ? rp.outlineLvl + 1 : 0;
}

function paraCss(rp: ResolvedPara): string {
  const css: string[] = [];
  if (rp.jc !== 'left') css.push(`text-align:${rp.jc === 'both' || rp.jc === 'distribute' ? 'justify' : rp.jc}`);
  if (rp.indLeft) css.push(`margin-left:${pt(rp.indLeft)}`);
  if (rp.indRight) css.push(`margin-right:${pt(rp.indRight)}`);
  if (rp.firstLine) css.push(`text-indent:${pt(rp.firstLine)}`);
  css.push(`margin-top:${pt(rp.spacingBefore)}`, `margin-bottom:${pt(rp.spacingAfter)}`);
  if (rp.lineRule === 'auto') css.push(`line-height:${(rp.line / 240 * 1.15).toFixed(2)}`);
  else css.push(`line-height:${pt(rp.line)}`);
  if (rp.shdFill) css.push(`background:#${rp.shdFill}`);
  if (rp.pageBreakBefore) css.push('page-break-before:always');
  return css.join(';');
}

const pt = (tw: number): string => `${+(tw / 20).toFixed(2)}pt`;

function paragraphHtml(ctx: Ctx, p: Paragraph, rp: ResolvedPara, inList: boolean): string {
  const h = inList ? 0 : headingLevel(rp);
  const tag = h ? `h${h}` : inList ? 'span' : 'p';
  const content = inlinesHtml(ctx, p.inlines, rp);
  const css = inList ? '' : paraCss(rp);
  return `<${tag}${css ? ` style="${css}"` : ''}>${content || (inList ? '' : '<br>')}</${tag}>`;
}

function runCss(r: ResolvedRun): string {
  const css: string[] = [`font-family:'${r.font.replace(/'/g, '')}'`, `font-size:${r.sz / 2}pt`];
  if (r.bold) css.push('font-weight:bold');
  if (r.italic) css.push('font-style:italic');
  const deco: string[] = [];
  if (r.underline) deco.push('underline');
  if (r.strike || r.dstrike) deco.push('line-through');
  if (deco.length) css.push(`text-decoration:${deco.join(' ')}`);
  if (r.color) css.push(`color:#${r.color}`);
  if (r.highlight) css.push(`background:${r.highlight}`);
  else if (r.shdFill) css.push(`background:#${r.shdFill}`);
  if (r.vertAlign === 'superscript') css.push('vertical-align:super;font-size:smaller');
  if (r.vertAlign === 'subscript') css.push('vertical-align:sub;font-size:smaller');
  if (r.caps) css.push('text-transform:uppercase');
  if (r.smallCaps) css.push('font-variant:small-caps');
  if (r.spacing) css.push(`letter-spacing:${r.spacing / 20}pt`);
  return css.join(';');
}

function inlinesHtml(ctx: Ctx, list: Inline[], rp: ResolvedPara): string {
  let s = '';
  for (const i of list) {
    switch (i.type) {
      case 'text':
      case 'raw': {
        if (!i.text) break;
        const r = ctx.res.run(i.props, rp.styleId, ctx.tableStyle ? { tableStyle: ctx.tableStyle } : undefined);
        if (r.vanish) break;
        s += `<span style="${runCss(r)}">${esc(i.text).replace(/ {2}/g, ' &nbsp;')}</span>`;
        break;
      }
      case 'tab':
        s += '<span style="white-space:pre">\t</span>';
        break;
      case 'break':
        s += i.kind === 'page' ? '<br style="page-break-before:always">' : '<br>';
        break;
      case 'image': {
        if (!ctx.images || !i.target) break;
        const bytes = ctx.doc.media.get(i.target) ?? ctx.doc.pkg.bytes(i.target);
        if (!bytes) break;
        const ext = i.target.split('.').pop()?.toLowerCase() ?? 'png';
        const alt = esc(i.descr ?? i.name ?? '');
        s += `<img src="data:${IMAGE_MIME[ext] ?? 'image/png'};base64,${base64(bytes)}" width="${Math.round(emuToPx(i.cx))}" height="${Math.round(emuToPx(i.cy))}" alt="${alt}">`;
        break;
      }
      case 'hyperlink': {
        const href = i.url ?? (i.anchor ? '#' + i.anchor : '');
        s += `<a href="${esc(href)}">${inlinesHtml(ctx, i.children, rp)}</a>`;
        break;
      }
      case 'field':
        s += inlinesHtml(ctx, i.result, rp);
        break;
      case 'bookmarkStart':
        if (i.name && !i.name.startsWith('_')) s += `<a id="${esc(i.name)}"></a>`;
        break;
      case 'wrap':
        if (i.tag === 'w:del' || i.tag === 'w:moveFrom') break;
        s += inlinesHtml(ctx, i.children, rp);
        break;
    }
  }
  return s;
}

function tableHtml(ctx: Ctx, t: Table): string {
  const sub: Ctx = { ...ctx, tableStyle: t.props.style };
  const st = t.props.style ? ctx.doc.styles.styles.get(t.props.style) : undefined;
  const borders = t.props.borders ?? st?.tblPr?.borders;
  const inside = borders?.insideH ?? borders?.top;
  const bw = inside && inside.val !== 'nil' && inside.val !== 'none' ? Math.max(1, Math.round(eighthPtToPx(inside.sz ?? 4))) : 0;
  const bc = inside ? (resolveColor(ctx.doc.theme, { val: inside.color, themeColor: inside.themeColor }) ?? '000000') : '000000';
  const cellBorder = bw ? `border:${bw}px solid #${bc};` : '';
  let s = `<table style="border-collapse:collapse">`;
  // rowspan from vMerge: count continuation cells below each restart
  const starts = t.rows.map((r) => {
    let g = r.props.gridBefore ?? 0;
    return r.cells.map((c) => {
      const x = g;
      g += c.props.gridSpan ?? 1;
      return x;
    });
  });
  t.rows.forEach((row, ri) => {
    s += '<tr>';
    row.cells.forEach((cell, ci) => {
      if (cell.props.vMerge === 'continue') return;
      let rowspan = 1;
      if (cell.props.vMerge === 'restart') {
        const g = starts[ri][ci];
        for (let k = ri + 1; k < t.rows.length; k++) {
          const j = starts[k].indexOf(g);
          if (j < 0 || t.rows[k].cells[j].props.vMerge !== 'continue') break;
          rowspan++;
        }
      }
      const span = cell.props.gridSpan ?? 1;
      const g0 = starts[ri][ci];
      const width = t.grid.slice(g0, g0 + span).reduce((a, b) => a + b, 0);
      const fill = cell.props.shd?.fill && cell.props.shd.fill !== 'auto' ? `background:#${cell.props.shd.fill};` : '';
      const va = cell.props.vAlign ? `vertical-align:${cell.props.vAlign === 'center' ? 'middle' : cell.props.vAlign};` : 'vertical-align:top;';
      s += `<td${span > 1 ? ` colspan="${span}"` : ''}${rowspan > 1 ? ` rowspan="${rowspan}"` : ''} style="${cellBorder}${fill}${va}padding:0 5.4pt;width:${Math.round(twipsToPx(width))}px">`;
      s += blocksHtml(sub, cell.blocks) + '</td>';
    });
    s += '</tr>';
  });
  return s + '</table>';
}

function base64(bytes: Uint8Array): string {
  let bin = '';
  const CHUNK = 0x8000;
  for (let i = 0; i < bytes.length; i += CHUNK) bin += String.fromCharCode(...bytes.subarray(i, i + CHUNK));
  return btoa(bin);
}

/** Plain text of blocks: paragraphs separated by newlines, cells by tabs. */
export function blocksToText(blocks: Block[]): string {
  const out: string[] = [];
  const inl = (list: Inline[]): string => {
    let s = '';
    for (const i of list) {
      if (i.type === 'text') s += i.text;
      else if (i.type === 'tab') s += '\t';
      else if (i.type === 'break') s += '\n';
      else if (i.type === 'field') s += inl(i.result);
      else if (i.type === 'hyperlink') s += inl(i.children);
      else if (i.type === 'wrap' && i.tag !== 'w:del' && i.tag !== 'w:moveFrom') s += inl(i.children);
      else if (i.type === 'raw' && i.text) s += i.text;
    }
    return s;
  };
  const walk = (bs: Block[]): void => {
    for (const b of bs) {
      if (b.type === 'p') out.push(inl(b.inlines));
      else if (b.type === 'tbl') for (const r of b.rows) out.push(r.cells.map((c) => blocksToText(c.blocks).replace(/\n/g, ' ')).join('\t'));
      else if (b.type === 'wrap') walk(b.blocks);
    }
  };
  walk(blocks);
  return out.join('\n');
}
