import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { before, describe, it } from "node:test";
import initSheetsWasm, { Workbook } from "./duke-sheets/generated/duke_sheets_wasm.js";
import { strToU8, zipSync } from "fflate";
import { calculateOnLoad, readSavedResults, safeCalculate } from "./safe-calculate.ts";

const CURRENCY_STYLE = 1;

function buildWorkbook({ formula = "1+1", cachedValue, definedNames = "", rows }: {
  formula?: string;
  cachedValue?: string;
  definedNames?: string;
  rows?: string;
}): Uint8Array {
  const cached = cachedValue === undefined ? "" : `<v>${cachedValue}</v>`;
  return zipSync({
    "[Content_Types].xml": strToU8(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>`
    ),
    "_rels/.rels": strToU8(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`
    ),
    "xl/workbook.xml": strToU8(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
${definedNames ? `<definedNames>${definedNames}</definedNames>` : ""}
</workbook>`
    ),
    "xl/_rels/workbook.xml.rels": strToU8(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`
    ),
    "xl/styles.xml": strToU8(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="1"><numFmt numFmtId="164" formatCode="&quot;$&quot;#,##0"/></numFmts>
<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>
</styleSheet>`
    ),
    "xl/worksheets/sheet1.xml": strToU8(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData>
${rows ?? `<row r="1"><c r="A1"><v>2500</v></c><c r="B1" s="${CURRENCY_STYLE}"><f>${formula}</f>${cached}</c></row>
<row r="2"><c r="A2"><v>1000</v></c></row>
<row r="3"><c r="A3"><v>250</v></c></row>`}
</sheetData>
</worksheet>`
    )
  });
}

function calculate(bytes: Uint8Array) {
  return safeCalculate(Workbook.fromBytes(bytes), { reparse: () => Workbook.fromBytes(bytes) });
}

describe("safeCalculate", () => {
  before(async () => {
    const wasmFile = readFileSync(
      new URL(import.meta.resolve("./duke-sheets/generated/duke_sheets_wasm_bg.wasm"))
    );
    await initSheetsWasm({ module_or_path: wasmFile });
  });

  it("keeps saved formula values when recalculation turns them into errors", () => {
    const result = calculate(
      buildWorkbook({
        formula: "TotalIncome",
        cachedValue: "3750",
        definedNames: `<definedName name="TotalIncome">SUM(Sheet1!$A$1:$A$3)</definedName>`
      })
    );

    assert.equal(result.calculated, false);
    assert.equal(result.skipReason, "calculate-regressed");
    assert.equal(result.workbook.getSheet(0).getFormattedValueAt(0, 1), "$3,750");
  });

  it("still calculates formulas that have no saved value", () => {
    const result = calculate(buildWorkbook({ formula: "SUM(A1:A3)" }));

    assert.equal(result.calculated, true);
    assert.equal(result.skipReason, null);
    assert.equal(result.workbook.getSheet(0).getFormattedValueAt(0, 1), "$3,750");
  });

  it("prefers the recalculated value when calculation succeeds", () => {
    const result = calculate(buildWorkbook({ formula: "SUM(A1:A3)", cachedValue: "1" }));

    assert.equal(result.calculated, true);
    assert.equal(result.workbook.getSheet(0).getFormattedValueAt(0, 1), "$3,750");
  });

  it("does not read an exclamation mark in a text as a sheet name", () => {
    const result = calculate(buildWorkbook({ formula: 'IF(A1&gt;0,"Over budget!","OK")' }));

    assert.equal(result.skipReason, null);
    assert.equal(result.workbook.getSheet(0).getFormattedValueAt(0, 1), "Over budget!");
  });

  it("still skips a formula that names a missing sheet", () => {
    const result = calculate(buildWorkbook({ formula: "Missing!A1" }));

    assert.equal(result.skipReason, "unresolved-sheet-refs");
  });
});

describe("calculateOnLoad", () => {
  const load = (bytes: Uint8Array, workbookXml = "", keepCalculated = false) => {
    const workbook = Workbook.fromBytes(bytes);
    const savedResults = readSavedResults(workbook, workbookXml);
    const result = calculateOnLoad(workbook, { reparse: () => Workbook.fromBytes(bytes), savedResults, keepCalculated });
    return { ...result, shown: result.workbook.getSheet(0).getFormattedValueAt(0, 1) };
  };
  const fullCalc = '<workbook><calcPr calcId="1" fullCalcOnLoad="1"/></workbook>';

  it("shows the saved result when the file has one", () => {
    const result = load(buildWorkbook({ formula: "SUM(A1:A3)", cachedValue: "1" }));

    assert.equal(result.calculated, true);
    assert.equal(result.shown, "$1");
  });

  it("calculates a file that saved no results", () => {
    assert.equal(load(buildWorkbook({ formula: "SUM(A1:A3)" })).shown, "$3,750");
  });

  it("calculates a file that asks for it, whose saved results can be placeholders", () => {
    assert.equal(load(buildWorkbook({ formula: "SUM(A1:A3)", cachedValue: "0" }), fullCalc).shown, "$3,750");
    assert.equal(load(buildWorkbook({ formula: "1/0", cachedValue: "0" }), fullCalc).shown, "#DIV/0!");
  });

  it("keeps the calculated results for a pivot refresh", () => {
    assert.equal(load(buildWorkbook({ formula: "SUM(A1:A3)", cachedValue: "1" }), "", true).shown, "$3,750");
  });

  // 5001 can't come from 1+1, so it tells a saved result from a calculated one.
  const column = (cells: string[]) => {
    const rows = cells.map((cell, index) => `<row r="${index + 1}">${cell.replace("<c", `<c r="A${index + 1}"`)}</row>`).join("");
    const bytes = buildWorkbook({ rows });
    const workbook = Workbook.fromBytes(bytes);
    const result = calculateOnLoad(workbook, { reparse: () => Workbook.fromBytes(bytes), savedResults: readSavedResults(workbook) });
    return cells.map((_, row) => result.workbook.getSheet(0).getCalculatedValueAt(row, 0).toString());
  };
  const SAVED = "<c><f>1+1</f><v>5001</v></c>";

  it("calculates when some formulas have no saved result", () => {
    assert.deepEqual(column([SAVED, "<c><f>1+5</f></c>", "<c><f>A2+1</f></c>"]), ["2", "6", "7"]);
  });

  it("calculates when a result depends on when the file is opened", () => {
    const [, today, later] = column([SAVED, "<c><f>TODAY()</f><v>43831</v></c>", "<c><f>A2+30</f><v>43861</v></c>"]);

    assert.ok(Number(today) > 43831);
    assert.equal(Number(later), Number(today) + 30);
  });

  it("keeps the saved results when a formula saved an empty text or only names TODAY() in a text", () => {
    assert.equal(column([SAVED, '<c t="str"><f>IF(1=2,1,"")</f><v></v></c>', '<c t="str"><f>"TODAY()"</f><v>TODAY()</v></c>'])[0], "5001");
  });
});
