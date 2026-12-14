import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import test from "node:test";
import { strToU8 } from "fflate";
import { initSync, parseXmlTree, Workbook } from "./duke-sheets/generated/duke_sheets_wasm.js";
import { chartMayReadCell, preservesSheetBounds, workbookHasFormulas } from "./value-edit.ts";
import { configureWorkbookXmlDecoder } from "./workbook-xml.ts";

initSync({ module: readFileSync(new URL("./duke-sheets/generated/duke_sheets_wasm_bg.wasm", import.meta.url)) });
configureWorkbookXmlDecoder(parseXmlTree);

test("only interior edits and populated boundary replacements preserve the sheet bounds", () => {
  const sheet = { minUsedRow: 2, minUsedCol: 1, maxUsedRow: 8, maxUsedCol: 5 };
  assert.ok(preservesSheetBounds(sheet, { row: 4, col: 3 }, 1, null));
  assert.ok(preservesSheetBounds(sheet, { row: 4, col: 3 }, null, 0));
  assert.ok(preservesSheetBounds(sheet, { row: 2, col: 5 }, 0, false));
  assert.ok(!preservesSheetBounds(sheet, { row: 2, col: 5 }, 0, ""));
  assert.ok(!preservesSheetBounds(sheet, { row: 8, col: 2 }, null, 1));
  assert.ok(!preservesSheetBounds(sheet, { row: 9, col: 2 }, 1, 2));
  assert.ok(!preservesSheetBounds(sheet, { row: 3, col: 0 }, 1, 2));
});

test("a formula on any worksheet disqualifies an isolated edit", t => {
  const workbook = new Workbook();
  const source = workbook.getSheet(0);
  const dependent = workbook.getSheet(workbook.addSheet("Totals"));
  t.after(() => { source.free(); dependent.free(); workbook.free(); });
  source.setCell("A1", 2);
  assert.equal(workbookHasFormulas(workbook), false);
  dependent.setFormula("B2", "=Sheet1!A1*2");
  assert.equal(workbookHasFormulas(workbook), true);
  dependent.setCell("B2", 4);
  assert.equal(workbookHasFormulas(workbook), false);
});

const data = { workbookSheetIndex: 1, name: "Year's data" };
const chart = (content: string) => strToU8(`<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">${content}</c:chartSpace>`);

test("chart dependencies include every referenced range and title across worksheets", () => {
  const xml = chart(`<c:title><c:strRef><c:f>'YEAR''S DATA'!$D$1</c:f></c:strRef></c:title>
    <c:val><c:numRef><c:f>'Year''s data'!$B$7:$B$2</c:f></c:numRef></c:val>
    <c:cat><c:strRef><c:f>A1:A7</c:f></c:strRef></c:cat>`);
  assert.ok(chartMayReadCell(xml, 0, data, { row: 0, col: 3 }));
  assert.ok(chartMayReadCell(xml, 0, data, { row: 6, col: 1 }));
  assert.ok(!chartMayReadCell(xml, 0, data, { row: 7, col: 1 }));
  assert.ok(!chartMayReadCell(xml, 0, data, { row: 1, col: 0 }));
  assert.ok(chartMayReadCell(xml, 1, data, { row: 1, col: 0 }));
  assert.ok(!chartMayReadCell(xml, 1, data, { row: 1, col: 2 }));
});

test("uncertain chart dependencies require a refresh", () => {
  for (const formula of ["DefinedName", "OFFSET(B2,1,0)", "'[External]Sheet1'!A1", "A1,B3"]) {
    assert.ok(chartMayReadCell(chart(`<c:f>${formula}</c:f>`), 0, data, { row: 2, col: 2 }));
  }
  assert.ok(chartMayReadCell(chart("<c:pivotSource/>"), 0, data, { row: 2, col: 2 }));
  assert.ok(chartMayReadCell(strToU8("<broken"), 0, data, { row: 2, col: 2 }));
});
