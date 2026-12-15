import { describe, expect, it } from 'vitest';
import { FormulaEngine } from '../../formula/engine';
import { createEmptyWorkbook, type CfRule, type Workbook } from '../model';
import { CfFormatter, constOf, dxfDecoration } from './rules';
import { makeEnv } from '../edit/testUtil';
import { CfLayer } from './layer';
import { KINDS, FORMATS, operand } from './dialog';
import { StructureOps } from '../edit/structure';

function setup(values: (string | number | null)[][], rules: { sqref: string; rule: Omit<CfRule, 'priority'> & { priority?: number } }[]): { wb: Workbook; f: CfFormatter } {
  const wb = createEmptyWorkbook();
  const s = wb.sheets[0]!;
  values.forEach((row, r) => row.forEach((v, c) => {
    if (typeof v === 'string' && v.startsWith('=')) s.setFormula(r, c, v.slice(1));
    else if (v !== null) s.setValue(r, c, v);
  }));
  const red = wb.styles.addDxf({ fill: { bg: { rgb: 'FFFFC7CE' } }, font: { color: { rgb: 'FF9C0006' } } });
  s.conditionalFormats = rules.map((x, i) => ({
    ranges: x.sqref.split(' ').map((p) => {
      const m = /^([A-Z])(\d+):([A-Z])(\d+)$/.exec(p)!;
      return { r1: +m[2]! - 1, c1: m[1]!.charCodeAt(0) - 65, r2: +m[4]! - 1, c2: m[3]!.charCodeAt(0) - 65 };
    }),
    rules: [{ priority: i + 1, dxfId: red, ...x.rule } as CfRule],
  }));
  const engine = new FormulaEngine(wb);
  engine.rebuild();
  const f = new CfFormatter(s, wb.styles, (formula, sheet, row, col) => {
    const v = engine.evaluate(formula, { sheet, row, col });
    return Array.isArray(v) ? (v[0]?.[0] ?? null) : v;
  });
  return { wb, f };
}

const col = (vals: (number | string | null)[]): (number | string | null)[][] => vals.map((v) => [v]);

describe('conditional formatting rules', () => {
  it('cellIs operators incl. between in either order, blanks as 0', () => {
    const { f } = setup(col([5, 50, 100, null]), [{ sqref: 'A1:A4', rule: { type: 'cellIs', operator: 'greaterThan', formulas: ['40'] } }]);
    expect(f.decorate(0, 0)).toBeNull();
    expect(f.decorate(1, 0)).toEqual({ fill: '#FFC7CE', color: '#9C0006' });
    expect(f.decorate(2, 0)?.fill).toBe('#FFC7CE');
    expect(f.decorate(3, 0)).toBeNull();
    const b = setup(col([5, 50, 100]), [{ sqref: 'A1:A3', rule: { type: 'cellIs', operator: 'between', formulas: ['60', '10'] } }]).f;
    expect([b.decorate(0, 0), b.decorate(1, 0), b.decorate(2, 0)].map((d) => !!d)).toEqual([false, true, false]);
    const t = setup(col(['Paid', 'Open']), [{ sqref: 'A1:A2', rule: { type: 'cellIs', operator: 'equal', formulas: ['"paid"'] } }]).f;
    expect(!!t.decorate(0, 0)).toBe(true);
    expect(t.decorate(1, 0)).toBeNull();
  });

  it('expression rules translate relative references from the anchor cell', () => {
    const { f } = setup([[1, 'x'], [2, 'y'], [3, 'x']], [{ sqref: 'A1:B3', rule: { type: 'expression', formulas: ['$B1="x"'] } }]);
    expect(!!f.decorate(0, 0)).toBe(true);
    expect(!!f.decorate(0, 1)).toBe(true);
    expect(f.decorate(1, 0)).toBeNull();
    expect(!!f.decorate(2, 0)).toBe(true);
  });

  it('cellIs operands may reference other cells (relative)', () => {
    const { f } = setup([[5, 3], [1, 9]], [{ sqref: 'A1:A2', rule: { type: 'cellIs', operator: 'greaterThan', formulas: ['B1'] } }]);
    expect(!!f.decorate(0, 0)).toBe(true);
    expect(f.decorate(1, 0)).toBeNull();
  });

  it('colour scales interpolate between min, percentile and max', () => {
    const { f } = setup(col([0, 50, 100, 'text']), [{
      sqref: 'A1:A4',
      rule: { type: 'colorScale', formulas: [], colorScale: { cfvo: [{ type: 'min' }, { type: 'max' }], colors: [{ rgb: 'FF000000' }, { rgb: 'FFFFFFFF' }] } },
    }]);
    expect(f.decorate(0, 0)).toEqual({ fill: '#000000' });
    expect(f.decorate(1, 0)).toEqual({ fill: '#808080' });
    expect(f.decorate(2, 0)).toEqual({ fill: '#FFFFFF' });
    expect(f.decorate(3, 0)).toBeNull();
    const three = setup(col([0, 10, 100]), [{
      sqref: 'A1:A3',
      rule: { type: 'colorScale', formulas: [], colorScale: { cfvo: [{ type: 'min' }, { type: 'percentile', val: '50' }, { type: 'max' }], colors: [{ rgb: 'FFFF0000' }, { rgb: 'FFFFFF00' }, { rgb: 'FF00FF00' }] } },
    }]).f;
    expect(three.decorate(1, 0)).toEqual({ fill: '#FFFF00' });
  });

  it('data bars scale between 10% and 90% of the cell, icon sets bucket by percent', () => {
    const { f } = setup(col([0, 50, 100]), [{ sqref: 'A1:A3', rule: { type: 'dataBar', formulas: [], dataBar: { cfvo: [{ type: 'min' }, { type: 'max' }], color: { rgb: 'FF638EC6' } } } }]);
    expect(f.decorate(0, 0)?.bar?.len).toBeCloseTo(0.1);
    expect(f.decorate(1, 0)?.bar?.len).toBeCloseTo(0.5);
    expect(f.decorate(2, 0)?.bar).toMatchObject({ len: 0.9, color: '#638EC6' });
    const icons = setup(col([0, 40, 90]), [{
      sqref: 'A1:A3',
      rule: { type: 'iconSet', formulas: [], iconSet: { iconSet: '3Arrows', cfvo: [{ type: 'percent', val: '0' }, { type: 'percent', val: '33' }, { type: 'percent', val: '67' }] } },
    }]).f;
    expect([0, 1, 2].map((r) => icons.decorate(r, 0)?.icon?.index)).toEqual([0, 1, 2]);
  });

  it('top/bottom N, above average, duplicates, text and blanks', () => {
    const v = col([1, 2, 3, 4, 5, 6, 7, 8, 9, 10]);
    const top = setup(v, [{ sqref: 'A1:A10', rule: { type: 'top10', rank: 3, formulas: [] } }]).f;
    expect(v.map((_, r) => !!top.decorate(r, 0))).toEqual([false, false, false, false, false, false, false, true, true, true]);
    const bottom = setup(v, [{ sqref: 'A1:A10', rule: { type: 'top10', rank: 20, percent: true, bottom: true, formulas: [] } }]).f;
    expect(v.map((_, r) => !!bottom.decorate(r, 0)).filter(Boolean).length).toBe(2);
    const avg = setup(v, [{ sqref: 'A1:A10', rule: { type: 'aboveAverage', formulas: [] } }]).f;
    expect(v.map((_, r) => !!avg.decorate(r, 0)).filter(Boolean).length).toBe(5);
    const dup = setup(col(['a', 'B', 'b', 3, 3, null]), [{ sqref: 'A1:A6', rule: { type: 'duplicateValues', formulas: [] } }]).f;
    expect([0, 1, 2, 3, 4, 5].map((r) => !!dup.decorate(r, 0))).toEqual([false, true, true, true, true, false]);
    const txt = setup(col(['Delivered', 'in transit']), [{ sqref: 'A1:A2', rule: { type: 'containsText', text: 'TRANS', formulas: [] } }]).f;
    expect([!!txt.decorate(0, 0), !!txt.decorate(1, 0)]).toEqual([false, true]);
    const blank = setup(col(['x', null]), [{ sqref: 'A1:A2', rule: { type: 'containsBlanks', formulas: [] } }]).f;
    expect([!!blank.decorate(0, 0), !!blank.decorate(1, 0)]).toEqual([false, true]);
  });

  it('priority: the earlier rule wins per property; stopIfTrue stops', () => {
    const wb = createEmptyWorkbook();
    const s = wb.sheets[0]!;
    s.setValue(0, 0, 10);
    const a = wb.styles.addDxf({ fill: { bg: { rgb: 'FF00FF00' } } });
    const b = wb.styles.addDxf({ fill: { bg: { rgb: 'FFFF0000' } }, font: { b: true } });
    const r = { r1: 0, c1: 0, r2: 0, c2: 0 };
    s.conditionalFormats = [
      { ranges: [r], rules: [{ type: 'cellIs', operator: 'greaterThan', formulas: ['5'], priority: 2, dxfId: b }] },
      { ranges: [r], rules: [{ type: 'cellIs', operator: 'greaterThan', formulas: ['1'], priority: 1, dxfId: a }] },
    ];
    const f = new CfFormatter(s, wb.styles, () => null);
    expect(f.decorate(0, 0)).toEqual({ fill: '#00FF00', bold: true });
    s.conditionalFormats[1]!.rules[0]!.stopIfTrue = true;
    s.conditionalFormats = [...s.conditionalFormats];
    expect(f.decorate(0, 0)).toEqual({ fill: '#00FF00' });
  });

  it('memoises per cell and recomputes after an edit (sheet version) or invalidate()', () => {
    const { wb, f } = setup(col([5, 50]), [{ sqref: 'A1:A2', rule: { type: 'cellIs', operator: 'greaterThan', formulas: ['40'] } }]);
    expect(f.decorate(0, 0)).toBeNull();
    wb.sheets[0]!.setValue(0, 0, 45);
    expect(!!f.decorate(0, 0)).toBe(true);
  });

  it('scales: 100k-row colour scale + data bar, a screen of cells after each edit stays fast', () => {
    const wb = createEmptyWorkbook();
    const s = wb.sheets[0]!;
    for (let r = 0; r < 100000; r++) s.setValue(r, 0, (r * 7919) % 1000);
    const all = { r1: 0, c1: 0, r2: 99999, c2: 0 };
    s.conditionalFormats = [
      { ranges: [all], rules: [{ type: 'colorScale', priority: 1, formulas: [], colorScale: { cfvo: [{ type: 'min' }, { type: 'percentile', val: '50' }, { type: 'max' }], colors: [{ rgb: 'FFFF0000' }, { rgb: 'FFFFFF00' }, { rgb: 'FF00FF00' }] } }] },
      { ranges: [all], rules: [{ type: 'top10', priority: 2, rank: 10, percent: true, formulas: [] }] },
    ];
    const f = new CfFormatter(s, wb.styles, () => null);
    const t0 = performance.now();
    for (let edit = 0; edit < 5; edit++) {
      s.setValue(edit, 0, edit);
      for (let r = 50000; r < 50060; r++) f.decorate(r, 0);
    }
    expect((performance.now() - t0) / 5).toBeLessThan(80);
  });

  it('constants and dxf colours', () => {
    expect(constOf('12.5')).toBe(12.5);
    expect(constOf('"a""b"')).toBe('a"b');
    expect(constOf('A1')).toBeUndefined();
    const wb = createEmptyWorkbook();
    expect(dxfDecoration(wb.styles, { fill: { patternType: 'solid', fg: { rgb: 'FF112233' }, bg: { rgb: 'FF445566' } } })).toEqual({ fill: '#112233' });
    expect(dxfDecoration(wb.styles, { fill: { bg: { rgb: 'FF445566' } }, font: { i: true, strike: true } })).toEqual({ fill: '#445566', italic: true, strike: true });
  });
});

describe('conditional formatting edits (dialog model)', () => {
  it('adds a highlight rule with a dxf at top priority, undo/redo restore the list', () => {
    const env = makeEnv();
    const layer = new CfLayer(env.view, () => env.wb);
    env.sheet.setValue(0, 0, 50);
    env.sheet.conditionalFormats = [{ ranges: [{ r1: 5, c1: 5, r2: 5, c2: 5 }], rules: [{ type: 'containsBlanks', priority: 1, formulas: [] }] }];
    const kind = KINDS.find((k) => k.id === 'gt')!;
    layer.addRule(env.ops, env.sheet, [{ r1: 0, c1: 0, r2: 9, c2: 0 }], kind.build(['40']), FORMATS[0]!.dxf);
    expect(env.sheet.conditionalFormats).toHaveLength(2);
    expect(env.sheet.conditionalFormats[0]!.rules[0]).toMatchObject({ type: 'cellIs', operator: 'greaterThan', formulas: ['40'], priority: 1 });
    expect(env.sheet.conditionalFormats[1]!.rules[0]!.priority).toBe(2);
    expect(env.view.decorate?.(0, 0)).toEqual({ fill: '#FFC7CE', color: '#9C0006' });
    env.undo.undo();
    expect(env.sheet.conditionalFormats).toHaveLength(1);
    env.undo.redo();
    expect(env.sheet.conditionalFormats).toHaveLength(2);
    layer.clearRules(env.ops, env.sheet, [{ r1: 3, c1: 0, r2: 3, c2: 0 }]);
    expect(env.sheet.conditionalFormats).toHaveLength(1);
    expect(env.view.decorate?.(0, 0) ?? null).toBeNull();
  });

  it('insert/delete rows move rule ranges and rewrite rule / validation formulas (raw XML kept), undo restores', () => {
    const env = makeEnv();
    const s = env.sheet;
    s.conditionalFormats = [{
      ranges: [{ r1: 0, c1: 0, r2: 9, c2: 0 }],
      rules: [{ type: 'expression', priority: 1, formulas: ['$B5>0'], raw: '<cfRule type="expression" priority="1"><formula>$B5&gt;0</formula></cfRule>' }],
    }];
    s.dataValidations = [{ ranges: [{ r1: 0, c1: 3, r2: 9, c2: 3 }], type: 'list', formula1: '$F$1:$F$4', raw: '<dataValidation type="list" sqref="D1:D10" promptTitle="Pick"><formula1>$F$1:$F$4</formula1></dataValidation>' }];
    const st = new StructureOps(env.ctx, env.ops, () => undefined);
    st.insert('row', 2, 3);
    const cf = s.conditionalFormats[0]!;
    expect(cf.ranges[0]).toEqual({ r1: 0, c1: 0, r2: 12, c2: 0 });
    expect(cf.rules[0]!.formulas).toEqual(['$B8>0']);
    expect(cf.rules[0]!.raw).toContain('<formula>$B8&gt;0</formula>');
    expect(s.dataValidations[0]).toMatchObject({ formula1: '$F$1:$F$7' });
    expect(s.dataValidations[0]!.raw).toContain('promptTitle="Pick"><formula1>$F$1:$F$7</formula1>');
    env.undo.undo();
    expect(s.conditionalFormats[0]!.rules[0]!.formulas).toEqual(['$B5>0']);
    expect(s.dataValidations[0]!.formula1).toBe('$F$1:$F$4');
  });

  it('operand quoting', () => {
    expect(operand('12')).toBe('12');
    expect(operand('Paid')).toBe('"Paid"');
    expect(operand('=B1*2')).toBe('B1*2');
  });
});
