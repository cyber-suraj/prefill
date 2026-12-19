import type { Model } from "@ironcalc/wasm-xlsx";

type SelectionCells = Pick<Model, "getFormattedCellValue" | "getCellType">;

/** The largest selection a chart will read; above it the panel explains the size instead of sampling. */
export const MAX_CHART_CELLS = 2000;

export interface ChartRange {
  top: number;
  left: number;
  bottom: number;
  right: number;
  /** Every cell the rectangle names, including cells beyond the chart cap. */
  total: number;
  /** True when the rectangle is larger than a chart may read; `cells` is then left empty. */
  tooLarge: boolean;
}

/** The rectangle a selection covers, and whether a chart may read all of it. */
export function chartRange(top: number, left: number, bottom: number, right: number): ChartRange {
  const total = (bottom - top + 1) * (right - left + 1);
  return { top, left, bottom, right, total, tooLarge: total > MAX_CHART_CELLS };
}

function numOf(text: string): number | null {
  const t = text.trim();
  if (!t || /^[A-Za-z#]+$/.test(t)) return null;
  const n = Number(t.replace(/[^0-9.eE+-]/g, ""));
  return Number.isFinite(n) ? n : null;
}

export type Selection = {
  sheet: number;
  top: number;
  left: number;
  bottom: number;
  right: number;
  cells: { r: number; c: number; text: string; value: number | null }[];
  single: boolean;
  total: number;
  tooLarge: boolean;
};

export function readSelection(model: SelectionCells & Pick<Model, "getSelectedView">): Selection | null {
  try {
    const v = model.getSelectedView();
    const [r1, c1, r2, c2] = v.range;
    return selectionFromRange(model, v.sheet, Math.min(r1, r2), Math.min(c1, c2), Math.max(r1, r2), Math.max(c1, c2));
  } catch {
    return null;
  }
}

export function selectionFromRange(model: SelectionCells, sheet: number, top: number, left: number, bottom: number, right: number): Selection | null {
  try {
    const range = chartRange(top, left, bottom, right);
    const cells: Selection["cells"] = [];
    if (!range.tooLarge)
      for (let r = top; r <= bottom; r++)
        for (let c = left; c <= right; c++) {
          const text = model.getFormattedCellValue(sheet, r, c);
          // IronCalc uses Excel TYPE() codes: 1 is a number, including evaluated formulas.
          const value = model.getCellType(sheet, r, c) === 1 ? numOf(text) : null;
          cells.push({ r, c, text, value });
        }
    return { sheet, ...range, cells, single: top === bottom && left === right };
  } catch {
    return null;
  }
}
