import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import test from "node:test";
import { initSync, Workbook } from "./duke-sheets/generated/duke_sheets_wasm.js";
import { clipboardNumberFormat, copiedCellText, pastedFormula, readClipboardRawValue, readPayloadCell, setNumberFormatAt, workerRowRawValue } from "./clipboard-cells.ts";
import type { XlsxCopiedCell } from "./types.ts";

initSync({
  module: readFileSync(
    new URL("./duke-sheets/generated/duke_sheets_wasm_bg.wasm", import.meta.url),
  ),
});

function sheet() {
  const workbook = new Workbook();
  return { workbook, worksheet: workbook.getSheet(workbook.addSheet("Clipboard")) };
}

// Mirrors getClipboardData (copy) followed by pasteStructuredClipboardData (paste) for a value cell.
function copyPaste(worksheet: ReturnType<typeof sheet>["worksheet"], from: [number, number], to: [number, number]) {
  const payload = JSON.parse(JSON.stringify({
    numberFormat: clipboardNumberFormat(worksheet.getCellStyleAt(...from)),
    raw: readClipboardRawValue(worksheet, ...from, false),
    value: worksheet.getFormattedValueAt(...from)
  }));
  const pasted = readPayloadCell(payload);
  worksheet.setCell(`${String.fromCharCode(65 + to[1])}${to[0] + 1}`, pasted.value);
  if (pasted.numberFormat !== undefined) setNumberFormatAt(worksheet, ...to, pasted.numberFormat);
}

test("copy and paste keeps a formatted number's full precision and format", () => {
  const { worksheet } = sheet();
  worksheet.setCell("A1", 1234.56789012345);
  worksheet.setCellStyleAt(0, 0, { numberFormat: { formatString: "#,##0.00" } });

  copyPaste(worksheet, [0, 0], [2, 2]);

  assert.equal(worksheet.getCellAt(2, 2).toJs(), 1234.56789012345);
  assert.equal(worksheet.getFormattedValueAt(2, 2), "1,234.57");
});

test("copy and paste keeps a date as a date serial with its format", () => {
  const { worksheet } = sheet();
  worksheet.setCell("A1", 45296);
  worksheet.setCellStyleAt(0, 0, { numberFormat: { formatString: "m/d/yyyy" } });

  copyPaste(worksheet, [0, 0], [1, 0]);

  assert.equal(worksheet.getCellAt(1, 0).toJs(), 45296);
  assert.equal(worksheet.getFormattedValueAt(1, 0), "1/5/2024");
});

test("pasting a General number resets the target cell's number format", () => {
  const { worksheet } = sheet();
  worksheet.setCell("A1", 5);
  worksheet.setCell("B1", 1);
  worksheet.setCellStyleAt(0, 1, { font: { bold: true }, numberFormat: { formatString: "m/d/yyyy" } });

  copyPaste(worksheet, [0, 0], [0, 1]);

  assert.equal(worksheet.getFormattedValueAt(0, 1), "5");
  assert.equal(worksheet.getCellStyleAt(0, 1).font.bold, true);
});

test("raw values keep their type", () => {
  const { workbook, worksheet } = sheet();
  worksheet.setCell("A1", true);
  worksheet.setCell("B1", "TRUE");
  worksheet.setFormula("C1", "=1/0");
  worksheet.setFormula("D1", "=2/3");
  workbook.calculate();

  assert.equal(readClipboardRawValue(worksheet, 0, 0, false), true);
  assert.equal(readClipboardRawValue(worksheet, 0, 1, false), "TRUE");
  assert.equal(readClipboardRawValue(worksheet, 0, 2, true), "#DIV/0!");
  assert.equal(readClipboardRawValue(worksheet, 0, 3, true), 2 / 3);
  assert.equal(readClipboardRawValue(worksheet, 0, 4, false), null);
});

test("General and unstyled cells carry no number format", () => {
  assert.equal(clipboardNumberFormat(null), null);
  assert.equal(clipboardNumberFormat({ font: { bold: true } }), null);
  assert.equal(clipboardNumberFormat({ numberFormat: { formatType: "builtin", id: 0, formatString: "General" } }), null);
  assert.deepEqual(clipboardNumberFormat({ numberFormat: { formatString: "0.0%" } }), { formatString: "0.0%" });
});

test("payload cells from older versions or other pages paste their display text", () => {
  assert.deepEqual(readPayloadCell({ value: "1,234.57" }), { numberFormat: undefined, value: "1,234.57" });
  assert.deepEqual(readPayloadCell({ raw: { evil: true }, value: "x" }), { numberFormat: undefined, value: "x" });
  assert.deepEqual(readPayloadCell({ raw: null, numberFormat: null, value: "" }), { numberFormat: null, value: "" });
  assert.deepEqual(readPayloadCell({ raw: 1, numberFormat: { formatString: 7 }, value: "1" }), { numberFormat: null, value: 1 });
  assert.deepEqual(readPayloadCell(42), { numberFormat: undefined, value: "" });
});

test("a copied formula moves its references and a cut one keeps them", () => {
  const to = { row: 4, col: 3 };
  assert.equal(pastedFormula({ formula: "=B2*C$2", from: { row: 1, col: 3 } }, to), "=B5*C$2");
  assert.equal(pastedFormula({ formula: "=B2*C$2" }, to), "=B2*C$2");
  assert.equal(pastedFormula({ formula: "=B2*C$2", from: { row: "1", col: 3 } }, to), "=B2*C$2");
});

test("resetting the number format of an unstyled cell gives it no style", () => {
  const { worksheet } = sheet();
  worksheet.setCell("A1", 1);
  setNumberFormatAt(worksheet, 0, 0, null);
  assert.equal(worksheet.getCellStyleAt(0, 0), null);
});

// The host formatter from the README: numbers at full precision, everything else as displayed.
const rawNumbers = ({ raw, formatted, isDate }: XlsxCopiedCell) => typeof raw === "number" && !isDate ? String(raw) : formatted;

// Mirrors the per-cell text getClipboardData builds for an editable workbook.
function copiedText(worksheet: ReturnType<typeof sheet>["worksheet"], row: number, col: number, formatCell?: (cell: XlsxCopiedCell) => string) {
  const formula = worksheet.getFormulaAt(row, col) ?? null;
  return copiedCellText(formatCell, {
    col,
    formatted: worksheet.getFormattedValueAt(row, col),
    formula,
    raw: readClipboardRawValue(worksheet, row, col, formula !== null),
    row
  }, worksheet.getCellStyleAt(row, col));
}

test("a copy formatter can copy a number's stored value instead of its displayed text", () => {
  const { workbook, worksheet } = sheet();
  worksheet.setCell("A1", 1234.56789012345);
  worksheet.setCellStyleAt(0, 0, { numberFormat: { formatString: "#,##0.00" } });
  worksheet.setFormula("B1", "=A1*2");
  worksheet.setCellStyleAt(0, 1, { numberFormat: { formatString: "#,##0" } });
  workbook.calculate();

  assert.equal(copiedText(worksheet, 0, 0), "1,234.57");
  assert.equal(copiedText(worksheet, 0, 0, rawNumbers), "1234.56789012345");
  assert.equal(copiedText(worksheet, 0, 1), "2,469");
  assert.equal(copiedText(worksheet, 0, 1, rawNumbers), "2469.1357802469");
});

test("a copy formatter is told which numbers are dates", () => {
  const { worksheet } = sheet();
  worksheet.setCell("A1", 45296);
  worksheet.setCellStyleAt(0, 0, { numberFormat: { formatString: "m/d/yyyy" } });
  worksheet.setCell("B1", "1/5/2024");
  worksheet.setCellStyleAt(0, 1, { numberFormat: { formatString: "m/d/yyyy" } });

  const seen: XlsxCopiedCell[] = [];
  const record = (cell: XlsxCopiedCell) => { seen.push(cell); return rawNumbers(cell); };

  assert.equal(copiedText(worksheet, 0, 0, record), "1/5/2024");
  assert.equal(copiedText(worksheet, 0, 1, record), "1/5/2024");
  assert.deepEqual(seen, [
    { col: 0, formatted: "1/5/2024", formula: null, isDate: true, raw: 45296, row: 0 },
    // Text in a date-formatted cell is not a date serial.
    { col: 1, formatted: "1/5/2024", formula: null, isDate: false, raw: "1/5/2024", row: 0 }
  ]);
});

test("a copy formatter receives the formula and the stored value of every kind of cell", () => {
  const { workbook, worksheet } = sheet();
  worksheet.setCell("A1", true);
  worksheet.setFormula("B1", "=1/0");
  worksheet.setFormula("C1", "=\"a\"&\"b\"");
  workbook.calculate();

  const seen: Array<Pick<XlsxCopiedCell, "formula" | "raw">> = [];
  const record = ({ formula, raw, formatted }: XlsxCopiedCell) => { seen.push({ formula, raw }); return formatted; };
  for (let col = 0; col < 4; col++) copiedText(worksheet, 0, col, record);

  assert.deepEqual(seen, [
    { formula: null, raw: true },
    { formula: "=1/0", raw: "#DIV/0!" },
    { formula: "=\"a\"&\"b\"", raw: "ab" },
    { formula: null, raw: null }
  ]);
});

test("a copy formatter that returns nothing keeps the displayed text", () => {
  const cell = { col: 0, formatted: "1,234.57", formula: null, raw: 1234.56789012345, row: 0 };
  assert.equal(copiedCellText(undefined, cell, null), "1,234.57");
  assert.equal(copiedCellText((() => undefined) as never, cell, null), "1,234.57");
  assert.equal(copiedCellText((({ raw }: XlsxCopiedCell) => raw) as never, cell, null), "1234.56789012345");
  assert.equal(copiedCellText(() => "", cell, null), "");
});

test("worker row batches give the same stored values as the worksheet", () => {
  const { workbook, worksheet } = sheet();
  worksheet.setCell("A1", 1234.56789012345);
  worksheet.setCellStyleAt(0, 0, { numberFormat: { formatString: "#,##0.00" } });
  worksheet.setCell("B1", 45296);
  worksheet.setCellStyleAt(0, 1, { numberFormat: { formatString: "m/d/yyyy" } });
  worksheet.setCell("C1", true);
  worksheet.setCell("D1", "TRUE");
  worksheet.setFormula("E1", "=1/0");
  worksheet.setFormula("F1", "=A1*2");
  worksheet.setCell("G1", "text");
  workbook.calculate();

  // The options the worker passes to getRowsBatch.
  type BatchCell = { col: number; formula?: string; generalAlignment?: unknown; numericValue?: unknown; style?: unknown; value: string };
  const [row] = (worksheet as unknown as {
    getRowsBatch: (startRow: number, maxRows: number, options: unknown) => Array<{ cells: BatchCell[] }>;
  }).getRowsBatch(0, 1, {
    includeFormulas: true,
    includeHyperlinks: true,
    includeMergeInfo: true,
    includeStyles: true,
    useFormattedValues: true
  });

  assert.equal(row.cells.length, 7);
  for (const cell of row.cells) {
    assert.equal(
      workerRowRawValue(cell, cell.value),
      readClipboardRawValue(worksheet, 0, cell.col, Boolean(cell.formula)),
      `column ${cell.col}`
    );
  }
  const text = (col: number) => copiedCellText(rawNumbers, {
    col,
    formatted: row.cells[col].value,
    formula: row.cells[col].formula || null,
    raw: workerRowRawValue(row.cells[col], row.cells[col].value),
    row: 0
  }, row.cells[col].style);
  assert.deepEqual([0, 1, 2, 5].map(text), ["1234.56789012345", "1/5/2024", "TRUE", "2469.1357802469"]);
  assert.equal(workerRowRawValue({}, ""), null);
});
