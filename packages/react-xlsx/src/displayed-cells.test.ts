import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import test from "node:test";
import { initSync, Workbook } from "./duke-sheets/generated/duke_sheets_wasm.js";
import { readClipboardRawValue } from "./clipboard-cells.ts";
import { displayedCellText, savedResultRaw } from "./displayed-cells.ts";
import type { XlsxDisplayedCell } from "./types.ts";

initSync({
  module: readFileSync(
    new URL("./duke-sheets/generated/duke_sheets_wasm_bg.wasm", import.meta.url),
  ),
});

const sheet = { name: "Budget", workbookSheetIndex: 2 };

function worksheet() {
  const workbook = new Workbook();
  return workbook.getSheet(workbook.addSheet("Budget"));
}

test("without a formatter a cell shows Excel's text", () => {
  assert.equal(displayedCellText(undefined, { col: 0, formatted: "1,234.57", formula: null, raw: 1234.567, row: 0 }, null, sheet), "1,234.57");
});

test("the formatter sees the stored value, number format and sheet, and its text is shown", () => {
  const ws = worksheet();
  ws.setCell("B3", 1234567);
  ws.setCellStyleAt(2, 1, { numberFormat: { formatString: "$#,##0.00" } });
  const seen: XlsxDisplayedCell[] = [];

  const text = displayedCellText(cell => {
    seen.push(cell);
    return "$1.2M";
  }, {
    col: 1,
    formatted: ws.getFormattedValueAt(2, 1),
    formula: null,
    raw: readClipboardRawValue(ws, 2, 1, false),
    row: 2
  }, ws.getCellStyleAt(2, 1), sheet);

  assert.equal(text, "$1.2M");
  assert.deepEqual(seen, [{
    col: 1,
    formatted: "$1,234,567.00",
    formula: null,
    isDate: false,
    numberFormat: "$#,##0.00",
    raw: 1234567,
    row: 2,
    sheetName: "Budget",
    workbookSheetIndex: 2
  }]);
});

test("a date serial is flagged and a General cell has no number format", () => {
  const ws = worksheet();
  ws.setCell("A1", 45296);
  ws.setCellStyleAt(0, 0, { numberFormat: { formatType: "builtin", id: 14 } });
  ws.setCell("A2", 7);
  const seen: XlsxDisplayedCell[] = [];
  const format = (cell: XlsxDisplayedCell) => { seen.push(cell); return undefined; };

  for (const row of [0, 1]) {
    displayedCellText(format, {
      col: 0,
      formatted: ws.getFormattedValueAt(row, 0),
      formula: null,
      raw: readClipboardRawValue(ws, row, 0, false),
      row
    }, ws.getCellStyleAt(row, 0), sheet);
  }

  assert.equal(seen[0].isDate, true);
  assert.equal(typeof seen[0].numberFormat, "string");
  assert.equal(seen[1].isDate, false);
  assert.equal(seen[1].numberFormat, null);
});

test("returning null or undefined keeps Excel's text", () => {
  const cell = { col: 0, formatted: "25%", formula: null, raw: 0.25, row: 0 };
  assert.equal(displayedCellText(() => null, cell, null, sheet), "25%");
  assert.equal(displayedCellText(() => undefined, cell, null, sheet), "25%");
  assert.equal(displayedCellText(() => "", cell, null, sheet), "");
});

test("empty cells never reach the formatter", () => {
  let calls = 0;
  const text = displayedCellText(() => { calls += 1; return "-"; }, { col: 0, formatted: "", formula: null, raw: null, row: 0 }, null, sheet);
  assert.equal(text, "");
  assert.equal(calls, 0);
});

test("a formula that returns an empty string still reaches the formatter", () => {
  assert.equal(displayedCellText(() => "-", { col: 0, formatted: "", formula: "=\"\"", raw: "", row: 0 }, null, sheet), "-");
});

test("a non-string result from an untyped caller is shown as text", () => {
  const format = (() => 42) as unknown as () => string;
  assert.equal(displayedCellText(format, { col: 0, formatted: "41", formula: null, raw: 41, row: 0 }, null, sheet), "42");
});

test("a formula showing its saved result reports that result as the stored value", () => {
  assert.equal(savedResultRaw("#NAME?", "=CUSTOMFN(A1)", "12.5", "12.5"), "12.5");
  assert.equal(savedResultRaw("#NAME?", "=CUSTOMFN(A1)", "#NAME?", "12.5"), "#NAME?");
  assert.equal(savedResultRaw(12.5, "=A1", "12.5", "12.5"), 12.5);
  assert.equal(savedResultRaw("text", null, "text", "text"), "text");
});
