/**
 * "Conditional formatting" dialog: add a highlight rule (cell value / text / duplicates / top-N / average /
 * custom formula), a 2- or 3-colour scale or a data bar to a range; list the sheet's rules with delete;
 * clear rules from the selection or the sheet.
 */
import { h } from '../../core/dom';
import { cellRef, formatSqref, parseSqref, type CfRule, type Dxf, type Range, type Sheet } from '../model';
import { dialog } from '../edit/menu';
import type { Ops } from '../edit/ops';
import type { CfLayer } from './layer';

type T = (s: string) => string;

interface Kind {
  id: string;
  label: string;
  /** Number of value inputs. */
  values: 0 | 1 | 2;
  /** Uses a highlight format (else: colour scale / data bar). */
  format: boolean;
  build(v: string[]): Omit<CfRule, 'priority'>;
}

/** Literal operand: numbers stay numbers, '=...' is a formula, anything else is a quoted string. */
export function operand(text: string): string {
  const t = text.trim();
  if (t.startsWith('=')) return t.slice(1);
  if (t !== '' && Number.isFinite(Number(t))) return t;
  return '"' + t.replace(/"/g, '""') + '"';
}

const cellIs = (operator: string) => (v: string[]): Omit<CfRule, 'priority'> => ({
  type: 'cellIs', operator, formulas: v.map(operand),
});

export const KINDS: Kind[] = [
  { id: 'gt', label: 'Greater than', values: 1, format: true, build: cellIs('greaterThan') },
  { id: 'lt', label: 'Less than', values: 1, format: true, build: cellIs('lessThan') },
  { id: 'between', label: 'Between', values: 2, format: true, build: cellIs('between') },
  { id: 'eq', label: 'Equal to', values: 1, format: true, build: cellIs('equal') },
  { id: 'text', label: 'Text that contains', values: 1, format: true, build: (v) => ({ type: 'containsText', operator: 'containsText', text: v[0] ?? '', formulas: [] }) },
  { id: 'dup', label: 'Duplicate values', values: 0, format: true, build: () => ({ type: 'duplicateValues', formulas: [] }) },
  { id: 'unique', label: 'Unique values', values: 0, format: true, build: () => ({ type: 'uniqueValues', formulas: [] }) },
  { id: 'top', label: 'Top N items', values: 1, format: true, build: (v) => ({ type: 'top10', rank: Math.max(1, Math.round(Number(v[0]) || 10)), formulas: [] }) },
  { id: 'bottom', label: 'Bottom N items', values: 1, format: true, build: (v) => ({ type: 'top10', rank: Math.max(1, Math.round(Number(v[0]) || 10)), bottom: true, formulas: [] }) },
  { id: 'above', label: 'Above average', values: 0, format: true, build: () => ({ type: 'aboveAverage', formulas: [] }) },
  { id: 'below', label: 'Below average', values: 0, format: true, build: () => ({ type: 'aboveAverage', aboveAverage: false, formulas: [] }) },
  { id: 'formula', label: 'Custom formula', values: 1, format: true, build: (v) => ({ type: 'expression', formulas: [(v[0] ?? '').replace(/^=/, '')] }) },
  {
    id: 'scale2', label: 'Color scale: white to green', values: 0, format: false,
    build: () => ({ type: 'colorScale', formulas: [], colorScale: { cfvo: [{ type: 'min' }, { type: 'max' }], colors: [{ rgb: 'FFFFFFFF' }, { rgb: 'FF63BE7B' }] } }),
  },
  {
    id: 'scale3', label: 'Color scale: red, yellow, green', values: 0, format: false,
    build: () => ({
      type: 'colorScale', formulas: [],
      colorScale: { cfvo: [{ type: 'min' }, { type: 'percentile', val: '50' }, { type: 'max' }], colors: [{ rgb: 'FFF8696B' }, { rgb: 'FFFFEB84' }, { rgb: 'FF63BE7B' }] },
    }),
  },
  { id: 'bar', label: 'Data bar: blue', values: 0, format: false, build: () => ({ type: 'dataBar', formulas: [], dataBar: { cfvo: [{ type: 'min' }, { type: 'max' }], color: { rgb: 'FF638EC6' } } }) },
  { id: 'barGreen', label: 'Data bar: green', values: 0, format: false, build: () => ({ type: 'dataBar', formulas: [], dataBar: { cfvo: [{ type: 'min' }, { type: 'max' }], color: { rgb: 'FF63BE7B' } } }) },
  {
    id: 'icons', label: 'Icon set: traffic lights', values: 0, format: false,
    build: () => ({ type: 'iconSet', formulas: [], iconSet: { iconSet: '3TrafficLights1', cfvo: [{ type: 'percent', val: '0' }, { type: 'percent', val: '33' }, { type: 'percent', val: '67' }] } }),
  },
];

export const FORMATS: { id: string; label: string; dxf: Dxf }[] = [
  { id: 'red', label: 'Light red fill with dark red text', dxf: { font: { color: { rgb: 'FF9C0006' } }, fill: { bg: { rgb: 'FFFFC7CE' } } } },
  { id: 'yellow', label: 'Yellow fill with dark yellow text', dxf: { font: { color: { rgb: 'FF9C5700' } }, fill: { bg: { rgb: 'FFFFEB9C' } } } },
  { id: 'green', label: 'Green fill with dark green text', dxf: { font: { color: { rgb: 'FF006100' } }, fill: { bg: { rgb: 'FFC6EFCE' } } } },
  { id: 'redFill', label: 'Light red fill', dxf: { fill: { bg: { rgb: 'FFFFC7CE' } } } },
  { id: 'redText', label: 'Red text', dxf: { font: { color: { rgb: 'FF9C0006' } } } },
  { id: 'bold', label: 'Bold text', dxf: { font: { b: true } } },
];

export function describeRule(r: CfRule, t: T): string {
  switch (r.type) {
    case 'cellIs': return `${t('Cell value')} ${r.operator ?? ''} ${r.formulas.join(t(' and '))}`;
    case 'expression': return `${t('Formula')}: =${r.formulas[0] ?? ''}`;
    case 'containsText': return `${t('Text contains')} "${r.text ?? ''}"`;
    case 'top10': return `${t(r.bottom ? 'Bottom' : 'Top')} ${r.rank ?? 10}${r.percent ? '%' : ''}`;
    case 'aboveAverage': return t(r.aboveAverage === false ? 'Below average' : 'Above average');
    case 'colorScale': return t('Color scale');
    case 'dataBar': return t('Data bar');
    case 'iconSet': return t('Icon set');
    case 'duplicateValues': return t('Duplicate values');
    case 'uniqueValues': return t('Unique values');
    default: return r.type;
  }
}

export function openCfDialog(host: HTMLElement, t: T, layer: CfLayer, ops: Ops, sheet: Sheet, selection: Range[], focusGrid: () => void): void {
  const kind = h('select', { class: 'snx-xlsx-input', 'data-testid': 'xlsx-cf-kind', 'aria-label': t('Rule') },
    ...KINDS.map((k) => h('option', { value: k.id }, t(k.label))));
  const v1 = h('input', { type: 'text', class: 'snx-xlsx-input', 'data-testid': 'xlsx-cf-value1', 'aria-label': t('Value') });
  const v2 = h('input', { type: 'text', class: 'snx-xlsx-input', 'data-testid': 'xlsx-cf-value2', 'aria-label': t('and') });
  const fmt = h('select', { class: 'snx-xlsx-input', 'data-testid': 'xlsx-cf-format', 'aria-label': t('Format') },
    ...FORMATS.map((f) => h('option', { value: f.id }, t(f.label))));
  const range = h('input', { type: 'text', class: 'snx-xlsx-input', value: formatSqref(selection), 'data-testid': 'xlsx-cf-range', 'aria-label': t('Apply to range') });
  const valueRow = h('div', { class: 'snx-xlsx-cf-row' }, v1, v2);
  const fmtField = h('label', { class: 'snx-xlsx-field' }, h('span', {}, t('Format')), fmt);
  const list = h('div', { class: 'snx-xlsx-cf-list', 'data-testid': 'xlsx-cf-list' });
  const error = h('div', { class: 'snx-xlsx-cf-error', role: 'alert' });

  const sync = (): void => {
    const k = KINDS.find((x) => x.id === kind.value)!;
    valueRow.style.display = k.values ? '' : 'none';
    v2.style.display = k.values === 2 ? '' : 'none';
    v1.placeholder = k.id === 'formula' ? '=A1>100' : k.id === 'top' || k.id === 'bottom' ? '10' : '';
    fmtField.style.display = k.format ? '' : 'none';
  };
  const renderList = (): void => {
    list.replaceChildren();
    sheet.conditionalFormats.forEach((cf, i) => {
      cf.rules.forEach((r, j) => {
        const del = h('button', { type: 'button', class: 'snx-xlsx-close', title: t('Delete rule'), 'aria-label': t('Delete rule'), 'data-testid': 'xlsx-cf-delete' }, '×');
        del.addEventListener('click', () => {
          layer.removeRuleAt(ops, sheet, i, j);
          renderList();
        });
        list.append(h('div', { class: 'snx-xlsx-cf-item' }, h('span', { class: 'snx-xlsx-cf-desc' }, describeRule(r, t)), h('span', { class: 'snx-xlsx-cf-range' }, formatSqref(cf.ranges)), del));
      });
    });
    if (!list.childElementCount) list.append(h('div', { class: 'snx-xlsx-cf-empty' }, t('No rules on this sheet.')));
  };
  kind.addEventListener('change', sync);

  const add = h('button', { type: 'button', class: 'snx-xlsx-btn primary', 'data-testid': 'xlsx-cf-add' }, t('Add rule'));
  const clearSel = h('button', { type: 'button', class: 'snx-xlsx-btn', 'data-testid': 'xlsx-cf-clear-sel' }, t('Clear from selection'));
  const clearAll = h('button', { type: 'button', class: 'snx-xlsx-btn', 'data-testid': 'xlsx-cf-clear-all' }, t('Clear sheet'));
  const close = h('button', { type: 'button', class: 'snx-xlsx-btn', 'data-testid': 'xlsx-cf-close' }, t('Close'));
  const dlg = dialog(host, t('Conditional formatting'), [
    h('label', { class: 'snx-xlsx-field' }, h('span', {}, t('Apply to range')), range),
    h('label', { class: 'snx-xlsx-field' }, h('span', {}, t('Format cells if')), kind),
    valueRow, fmtField, error,
    h('div', { class: 'snx-xlsx-cf-head' }, t('Rules on this sheet')), list,
  ], [clearSel, clearAll, close, add], 'xlsx-cf-dialog');
  dlg.classList.add('snx-xlsx-cf');

  add.addEventListener('click', () => {
    const ranges = parseSqref(range.value.toUpperCase().replace(/[,;]/g, ' ').replace(/\$/g, ''));
    if (!ranges.length) {
      error.textContent = t('Enter a valid range, for example A1:B10.');
      return;
    }
    const k = KINDS.find((x) => x.id === kind.value)!;
    const vals = [v1.value, v2.value].slice(0, k.values);
    if (vals.some((v) => !v.trim()) && k.id !== 'text') {
      error.textContent = t('Enter a value.');
      return;
    }
    error.textContent = '';
    const dxf = k.format ? FORMATS.find((f) => f.id === fmt.value)?.dxf : undefined;
    const rule = k.build(vals);
    // Excel stores the text test as a formula on the top-left cell as well.
    if (rule.type === 'containsText' && !rule.formulas.length) {
      rule.formulas = [`NOT(ISERROR(SEARCH(${operand(rule.text ?? '')},${cellRef(ranges[0]!.r1, ranges[0]!.c1)})))`];
    }
    layer.addRule(ops, sheet, ranges, rule, dxf);
    renderList();
  });
  clearSel.addEventListener('click', () => {
    layer.clearRules(ops, sheet, selection);
    renderList();
  });
  clearAll.addEventListener('click', () => {
    layer.clearRules(ops, sheet, null);
    renderList();
  });
  close.addEventListener('click', () => {
    dlg.remove();
    focusGrid();
  });
  dlg.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') {
      dlg.remove();
      focusGrid();
    }
  });
  sync();
  renderList();
  kind.focus();
}
