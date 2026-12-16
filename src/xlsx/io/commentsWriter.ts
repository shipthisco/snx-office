/**
 * Writes edited cell comments (legacy "notes") back to the package: the comments part, a VML drawing
 * with one note shape per comment (Excel needs it to show them), the sheet relationships, the content
 * types and the sheet's <legacyDrawing> element. Only runs for sheets whose comments were edited; an
 * existing VML part that also holds other shapes (form controls) is left untouched.
 */
import type { OpcPackage } from '../../core/zip';
import { resolveTarget } from '../../core/zip';
import type { Sheet } from '../model/sheet';
import { cellRef } from '../model/refs';
import { escapeAttr, escapeText } from './xmlTree';
import type { Rel } from './sheetParts';

const XML_HEADER = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const RT = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const CT_COMMENTS = 'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml';
export const CT_VML = 'application/vnd.openxmlformats-officedocument.vmlDrawing';

export interface CommentsHost {
  pkg: OpcPackage;
  setOverride(path: string, type: string): void;
  removeOverride(path: string): void;
  setDefault(ext: string, type: string): void;
  newRelId(): string;
}

export function commentsXml(sheet: Sheet): string {
  const authors: string[] = [];
  const idOf = (a: string): number => {
    let i = authors.indexOf(a);
    if (i < 0) i = authors.push(a) - 1;
    return i;
  };
  let list = '';
  for (const c of sheet.comments) {
    const id = idOf(c.author);
    list += `<comment ref="${cellRef(c.row, c.col)}" authorId="${id}"><text><t xml:space="preserve">${escapeText(c.text)}</t></text></comment>`;
  }
  if (!authors.length) authors.push('');
  return XML_HEADER + '<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors>' +
    authors.map((a) => `<author>${escapeText(a)}</author>`).join('') + `</authors><commentList>${list}</commentList></comments>`;
}

export function vmlXml(sheet: Sheet, idmap: number): string {
  let s = '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">' +
    `<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${idmap}"/></o:shapelayout>` +
    '<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>';
  sheet.comments.forEach((c, i) => {
    const sid = idmap * 1024 + i + 1;
    s += `<v:shape id="_x0000_s${sid}" type="#_x0000_t202" style="position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:108pt;height:59.25pt;z-index:${i + 1};visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto">` +
      '<v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/>' +
      '<v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox>' +
      `<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${c.col + 1}, 15, ${Math.max(0, c.row - 1)}, 2, ${c.col + 3}, 15, ${c.row + 3}, 16</x:Anchor>` +
      `<x:AutoFill>False</x:AutoFill><x:Row>${c.row}</x:Row><x:Column>${c.col}</x:Column></x:ClientData></v:shape>`;
  });
  return s + '</xml>';
}

function onlyNotes(vml: string): boolean {
  const types = vml.match(/ObjectType="([^"]*)"/g) ?? [];
  return types.every((t) => t === 'ObjectType="Note"');
}

function freePath(pkg: OpcPackage, pattern: (n: number) => string): string {
  let n = 1;
  while (pkg.has(pattern(n))) n++;
  return pattern(n);
}

/**
 * Rewrite the comment parts of an edited sheet. `rels` (the sheet's relationships) is updated in place.
 * Returns true when the relationships changed.
 */
export function syncComments(host: CommentsHost, sheet: Sheet, rels: Rel[], sheetIndex: number): boolean {
  const { pkg } = host;
  let changed = false;
  const cRelIdx = rels.findIndex((r) => r.type.endsWith('/comments'));
  const vRelIdx = rels.findIndex((r) => r.type.endsWith('/vmlDrawing'));
  const vPath = vRelIdx >= 0 ? resolveTarget(sheet.partPath, rels[vRelIdx]!.target) : null;
  const vmlOwned = vPath === null || onlyNotes(pkg.text(vPath) ?? '');
  const empty = sheet.comments.length === 0;

  // Comments part.
  if (empty) {
    if (cRelIdx >= 0) {
      const p = resolveTarget(sheet.partPath, rels[cRelIdx]!.target);
      pkg.delete(p);
      host.removeOverride(p);
      rels.splice(cRelIdx, 1);
      changed = true;
    }
  } else {
    let p: string;
    if (cRelIdx >= 0) p = resolveTarget(sheet.partPath, rels[cRelIdx]!.target);
    else {
      p = freePath(pkg, (n) => `xl/comments${n}.xml`);
      rels.push({ id: host.newRelId(), type: RT + 'comments', target: '/' + p, external: false });
      changed = true;
    }
    pkg.setText(p, commentsXml(sheet));
    host.setOverride(p, CT_COMMENTS);
  }

  // VML note shapes.
  if (!vmlOwned) return changed;
  const vIdx = rels.findIndex((r) => r.type.endsWith('/vmlDrawing'));
  if (empty) {
    if (vIdx >= 0 && vPath) {
      pkg.delete(vPath);
      const id = rels[vIdx]!.id;
      rels.splice(vIdx, 1);
      sheet.raw = sheet.raw.filter((e) => !(e.name === 'legacyDrawing' && e.xml.includes(`"${id}"`)));
      changed = true;
    }
    return changed;
  }
  let path = vPath;
  if (!path || vIdx < 0) {
    path = freePath(pkg, (n) => `xl/drawings/vmlDrawing${n}.vml`);
    const id = host.newRelId();
    rels.push({ id, type: RT + 'vmlDrawing', target: '/' + path, external: false });
    sheet.raw = sheet.raw.filter((e) => e.name !== 'legacyDrawing');
    sheet.raw.push({ name: 'legacyDrawing', xml: `<legacyDrawing xmlns:r="${REL_NS}" r:id="${escapeAttr(id)}"/>` });
    changed = true;
  }
  pkg.setText(path, vmlXml(sheet, sheetIndex + 1));
  host.setDefault('vml', CT_VML);
  return changed;
}
