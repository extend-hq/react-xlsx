import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import test from "node:test";
import { initSync, Workbook } from "./duke-sheets/generated/duke_sheets_wasm.js";
import { moveFormulaReferences } from "./formula-references.ts";

initSync({
  module: readFileSync(
    new URL("./duke-sheets/generated/duke_sheets_wasm_bg.wasm", import.meta.url),
  ),
});

const move = (formula: string, rows: number, cols = 0) =>
  moveFormulaReferences(formula, { row: 9, col: 9 }, { row: 9 + rows, col: 9 + cols });

test("relative references move and pinned parts stay", () => {
  assert.equal(move("=B2*C2", 1), "=B3*C3");
  assert.equal(move("=$B$2*C$1+$D2", 1, 1), "=$B$2*D$1+$D3");
  assert.equal(move("=SUM(B$2:B2)", 3), "=SUM(B$2:B5)");
  assert.equal(move("=Z1+$Z1", 0, 1), "=AA1+$Z1");
  assert.equal(move("=SUM(Rates!A1:Rates!B2)", 1), "=SUM(Rates!A2:Rates!B3)");
  assert.equal(move("=SUM(OFFSET(A1,1,0):B5)", 1), "=SUM(OFFSET(A2,1,0):B6)");
});

test("whole columns and rows move along their own axis", () => {
  assert.equal(move("=SUM(A:$B)+SUM(1:$2)", 1, 1), "=SUM(B:$B)+SUM(2:$2)");
});

test("references that name a sheet move, unless they are left out", () => {
  assert.equal(move("=Rates!B2*'Q1 A1'!C2", 1), "=Rates!B3*'Q1 A1'!C3");
  assert.equal(move("=[1]Rates!A1+'[Book 1.xlsx]It''s'!A1", 1), "=[1]Rates!A2+'[Book 1.xlsx]It''s'!A2");
  assert.equal(move("=SUM(Jan:Mar!A1)", 1), "=SUM(Jan:Mar!A2)");
  assert.equal(
    moveFormulaReferences("=B2*Rates!B2", { row: 1, col: 0 }, { row: 2, col: 0 }, sheetName => sheetName === null),
    "=B3*Rates!B2"
  );
});

test("text, names, functions and table columns that look like references stay", () => {
  assert.equal(move('=IF(A2="A2","B2",LOG10(A2))', 1), '=IF(A3="A2","B2",LOG10(A3))');
  assert.equal(move("=TaxRate2024+Q1_A1+1E5+A1", 1), "=TaxRate2024+Q1_A1+1E5+A2");
  assert.equal(move("=Table1[[#This Row],[A1]]*A1", 1), "=Table1[[#This Row],[A1]]*A2");
  assert.equal(move("=Tbl1[A1]+'A1 data'!Total+#REF!+ABC9999999", 1), "=Tbl1[A1]+'A1 data'!Total+#REF!+ABC9999999");
});

test("a reference that leaves the sheet becomes #REF!", () => {
  assert.equal(move("=A1+B5", -1), "=#REF!+B4");
  assert.equal(move("=SUM(Rates!A1:B2)", 0, -1), "=SUM(#REF!)");
  assert.equal(move("=B1048576", 1), "=#REF!");
  assert.equal(move("=XFD1", 0, 1), "=#REF!");
});

test("a formula filled down totals its own row", () => {
  const workbook = new Workbook();
  const worksheet = workbook.getSheet(workbook.addSheet("Orders"));
  for (const [row, price, count] of [[1, 12, 3], [2, 80, 1], [3, 25, 4]]) {
    worksheet.setCell(`B${row}`, price);
    worksheet.setCell(`C${row}`, count);
  }
  worksheet.setFormula("D1", "=B1*C1");
  for (const row of [1, 2]) {
    worksheet.setFormula(`D${row + 1}`, moveFormulaReferences(worksheet.getFormulaAt(0, 3)!, { row: 0, col: 3 }, { row, col: 3 }));
  }
  workbook.calculate();
  assert.deepEqual([0, 1, 2].map(row => worksheet.getCalculatedValueAt(row, 3).asNumber()), [36, 80, 100]);
});
