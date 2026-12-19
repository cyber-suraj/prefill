import assert from "node:assert/strict";
import test from "node:test";
import { selectionSummary } from "./grid.ts";
import { initSync, Model } from "@ironcalc/wasm-xlsx";
import { readFileSync } from "node:fs";
import { chartRange, readSelection, selectionFromRange } from "./viz.ts";

test("a partial range never reports its sampled values as selection statistics", () => {
  // A1 = 1, A2001 = 99: the sample stops before the last selected row.
  const sample = Array.from({ length: 2000 }, (_, i) => ({ value: i === 0 ? 1 : null }));
  assert.equal(selectionSummary(sample, 2001), "too-large");
  assert.equal(selectionSummary(sample, 100 * 21), "too-large");
  assert.deepEqual(selectionSummary(sample, 2000), { sum: 1, avg: 1, count: 1, min: 1, max: 1, median: 1 });
});

test("smaller selections still summarize all numeric cells, including zero", () => {
  assert.deepEqual(selectionSummary([{ value: 0 }, { value: null }, { value: 8 }], 3),
    { sum: 8, avg: 4, count: 2, min: 0, max: 8, median: 4 });
  assert.equal(selectionSummary([{ value: null }], 1), null);
});

test("selection median ignores blanks and keeps the original order", () => {
  const cells = [90, null, 1, 2].map((value) => ({ value }));
  assert.deepEqual(selectionSummary(cells, cells.length),
    { sum: 93, avg: 31, count: 3, min: 1, max: 90, median: 2 });
  assert.deepEqual(cells.map(({ value }) => value), [90, null, 1, 2]);
});

test("an even selection averages its two middle values", () => {
  const cells = [20, 2, 9, 1].map((value) => ({ value }));
  assert.deepEqual(selectionSummary(cells, cells.length),
    { sum: 32, avg: 8, count: 4, min: 1, max: 20, median: 5.5 });
  assert.deepEqual(cells.map(({ value }) => value), [20, 2, 9, 1]);
  assert.deepEqual(selectionSummary([{ value: 0 }], 1),
    { sum: 0, avg: 0, count: 1, min: 0, max: 0, median: 0 });
});

test("a chart reads a 2,000-cell range and explains anything larger", () => {
  assert.deepEqual(chartRange(1, 1, 1000, 2), { top: 1, left: 1, bottom: 1000, right: 2, total: 2000, tooLarge: false });
  assert.equal(chartRange(1, 1, 1001, 2).total, 2002);
  assert.equal(chartRange(1, 1, 1001, 2).tooLarge, true);
  // 667 rows of 3 columns is 2,001 cells, so the final row would be partial.
  assert.equal(chartRange(1, 1, 667, 3).total, 2001);
  assert.equal(chartRange(1, 1, 667, 3).tooLarge, true);
  // A smaller selection charts again.
  assert.deepEqual(chartRange(1, 1, 10, 2), { top: 1, left: 1, bottom: 10, right: 2, total: 20, tooLarge: false });
});

test("explicit and suggested charts preserve labels containing digits", () => {
  const wasm = new URL("./wasm_bg.wasm", import.meta.resolve("@ironcalc/wasm-xlsx"));
  initSync({ module: readFileSync(wasm) });
  const model = new Model("Quarterly sales", "en", "UTC", "en");
  try {
    const cells = [
      ["Quarter", "Sales"],
      ["Q1", "20"],
      ["Q2", "0"],
      ["Room 101", "=7*5"],
    ];
    for (const [r, row] of cells.entries())
      for (const [c, value] of row.entries())
        model.setUserInput(0, r + 1, c + 1, value);
    model.evaluate();
    model.setSelectedRange(1, 1, 4, 2);
    const explicit = readSelection(model);
    model.setSelectedRange(1, 1, 1, 1);
    const suggested = selectionFromRange(model, 0, 1, 1, 4, 2);
    assert.ok(explicit && suggested);
    const expected = [
      ["Quarter", null], ["Sales", null],
      ["Q1", null], ["20", 20],
      ["Q2", null], ["0", 0],
      ["Room 101", null], ["35", 35],
    ];
    const values = (selection: typeof explicit) => selection.cells.map(({ text, value }) => [text, value]);
    assert.deepEqual({ explicit: values(explicit), suggested: values(suggested) }, { explicit: expected, suggested: expected });
  } finally {
    model.free();
  }
});
