/** Test helpers: a jsdom canvas stub and an EditContext over a real SheetView. */
import { UndoManager } from '../../core/undo';
import { createEmptyWorkbook, type Sheet, type Workbook } from '../model';
import { SheetView } from '../view/sheetView';
import { CalcBridge } from './calc';
import { Ops, type EditContext } from './ops';

/** jsdom has no canvas: a no-op 2D context with a fixed-advance measureText. */
export function stubCanvas(): void {
  const proto = HTMLCanvasElement.prototype as unknown as { getContext: () => unknown };
  proto.getContext = function () {
    const target: Record<string, unknown> = { font: '10px x', measureText: (t: string) => ({ width: t.length * 7 }) };
    return new Proxy(target, {
      get: (o, k: string) => (k in o ? o[k] : () => undefined),
      set: (o, k: string, v) => ((o[k] = v), true),
    });
  };
}

export interface TestEnv {
  wb: Workbook;
  sheet: Sheet;
  view: SheetView;
  ctx: EditContext;
  ops: Ops;
  calc: CalcBridge;
  undo: UndoManager;
  messages: string[];
}

export function makeEnv(wb: Workbook = createEmptyWorkbook()): TestEnv {
  stubCanvas();
  const view = new SheetView(wb);
  const sheet = wb.sheets[0]!;
  view.setSheet(sheet);
  const undo = new UndoManager(500, 0);
  const messages: string[] = [];
  const calc: CalcBridge = new CalcBridge(() => wb, (cells) => {
    for (const c of cells) if (c.sheet === view.sheet.name) view.invalidate({ r1: c.row, c1: c.col, r2: c.row, c2: c.col });
  });
  const ctx: EditContext = {
    wb, view, undo, calc,
    canEdit: () => true,
    changed: () => undefined,
    showSheet: (s) => {
      if (view.sheet !== s) view.setSheet(s);
    },
    message: (m) => messages.push(m),
  };
  return { wb, sheet, view, ctx, ops: new Ops(ctx), calc, undo, messages };
}
