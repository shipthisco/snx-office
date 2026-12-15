/**
 * Basic printing: the used range of the active sheet (or the selection) becomes an HTML table with the
 * cell look (fonts, fills, alignment, thin borders) in a hidden iframe, then the browser prints it.
 * Large sheets are capped so the print document stays manageable.
 */
import type { Range, Sheet, Workbook } from '../model';
import { T_BLANK } from '../model';
import { formatValue } from '../../formula/numfmt';
import { colWidthToPx, defaultColPx, ptToPx } from './axis';
import { StyleCache } from './cellCache';

const MAX_PRINT_CELLS = 200_000;

function esc(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

export function sheetToPrintHtml(wb: Workbook, sheet: Sheet, range: Range | null, title: string): string {
  const used = range ?? sheet.usedRange();
  const sc = new StyleCache(wb.styles, wb.theme.minorFont, wb.theme.majorFont);
  if (!used) return `<!doctype html><html><head><title>${esc(title)}</title></head><body></body></html>`;
  const cols = Math.min(used.c2, used.c1 + 255) - used.c1 + 1;
  const r2 = Math.min(used.r2, used.r1 + Math.floor(MAX_PRINT_CELLS / cols));
  const defW = defaultColPx(sheet.defaultColWidth, sheet.formatPrAttrs['defaultColWidth'] !== undefined);
  const parts: string[] = [];
  parts.push(`<!doctype html><html><head><meta charset="utf-8"><title>${esc(title)}</title><style>
    body{margin:0;font-family:Calibri,Carlito,Arial,sans-serif}
    table{border-collapse:collapse;table-layout:fixed}
    td{overflow:hidden;white-space:nowrap;padding:0 2px;font-size:11pt;vertical-align:bottom}
    td.w{white-space:pre-wrap}
    @page{margin:12mm}
  </style></head><body><table><colgroup>`);
  for (let c = used.c1; c < used.c1 + cols; c++) {
    const p = sheet.cols.get(c);
    const w = p?.hidden ? 0 : p?.width !== undefined ? colWidthToPx(p.width) : defW;
    parts.push(`<col style="width:${w}px">`);
  }
  parts.push('</colgroup>');
  const skip = new Set<number>();
  for (let r = used.r1; r <= r2; r++) {
    const rp = sheet.rows.get(r);
    if (rp?.hidden) continue;
    const ht = rp?.ht !== undefined ? ptToPx(rp.ht) : ptToPx(sheet.defaultRowHeight);
    parts.push(`<tr style="height:${ht}px">`);
    for (let c = used.c1; c < used.c1 + cols; c++) {
      if (skip.has(r * 16384 + c)) continue;
      const m = sheet.merges.size ? sheet.merges.find(r, c) : undefined;
      let span = '';
      if (m) {
        span = ` rowspan="${m.r2 - m.r1 + 1}" colspan="${m.c2 - m.c1 + 1}"`;
        for (let rr = m.r1; rr <= m.r2; rr++) for (let cc = m.c1; cc <= m.c2; cc++) if (rr !== r || cc !== c) skip.add(rr * 16384 + cc);
      }
      const xf = sheet.getStyle(r, c);
      const st = sc.get(xf);
      const css: string[] = [];
      if (xf) {
        if (st.fill) css.push(`background:${st.fill}`);
        if (st.color !== '#000000') css.push(`color:${st.color}`);
        if (st.fontPrefix.includes('bold')) css.push('font-weight:bold');
        if (st.fontPrefix.includes('italic')) css.push('font-style:italic');
        if (st.underline || st.strike) css.push(`text-decoration:${st.underline ? 'underline ' : ''}${st.strike ? 'line-through' : ''}`);
        if (st.sizePt !== 11) css.push(`font-size:${st.sizePt}pt`);
        css.push(`font-family:'${st.family.replace(/['"<>&\\;]/g, '')}'`);
        for (const side of ['top', 'right', 'bottom', 'left'] as const) {
          const e = st[side];
          if (e) css.push(`border-${side}:${e.style === 'medium' ? 2 : e.style === 'thick' ? 3 : 1}px ${e.style === 'double' ? 'double' : e.style.includes('ash') ? 'dashed' : e.style.includes('ot') ? 'dotted' : 'solid'} ${e.color}`);
        }
        if (st.valign === 'top' || st.valign === 'center') css.push(`vertical-align:${st.valign === 'center' ? 'middle' : 'top'}`);
      }
      let text = '';
      let align = '';
      if (sheet.cells.type(r, c) > T_BLANK) {
        const v = sheet.getValue(r, c);
        const res = formatValue(v, st.numFmt, { date1904: wb.date1904 });
        text = res.text;
        if (res.color) css.push(`color:${res.color}`);
        align = st.halign === 'general' ? (typeof v === 'number' ? 'right' : typeof v === 'boolean' ? 'center' : '') : st.halign === 'centerContinuous' ? 'center' : st.halign;
      } else if (st.halign !== 'general') align = st.halign;
      if (align && align !== 'left') css.push(`text-align:${align === 'distributed' ? 'center' : align}`);
      parts.push(`<td${span}${st.wrap ? ' class="w"' : ''}${css.length ? ` style="${css.join(';')}"` : ''}>${esc(text)}</td>`);
    }
    parts.push('</tr>');
  }
  parts.push('</table></body></html>');
  return parts.join('');
}

export function printHtml(doc: Document, html: string): void {
  const frame = doc.createElement('iframe');
  frame.setAttribute('aria-hidden', 'true');
  frame.style.cssText = 'position:fixed;right:0;bottom:0;width:0;height:0;border:0;visibility:hidden';
  frame.addEventListener('load', () => {
    const w = frame.contentWindow;
    if (!w) return frame.remove();
    const cleanup = (): void => {
      setTimeout(() => frame.remove(), 1000);
    };
    w.addEventListener('afterprint', cleanup);
    try {
      w.focus();
      w.print();
    } finally {
      cleanup();
    }
  }, { once: true });
  frame.srcdoc = html;
  doc.body.append(frame);
}
