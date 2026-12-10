import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import test from "node:test";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { initSync, Workbook } from "./duke-sheets/generated/duke_sheets_wasm.js";

initSync({ module: readFileSync(new URL("./duke-sheets/generated/duke_sheets_wasm_bg.wasm", import.meta.url)) });

test("a solid conditional-format fill keeps its background color on export", (t) => {
  const blank = new Workbook();
  t.after(() => blank.free());
  const parts = unzipSync(blank.saveXlsxBytes());
  const namespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  parts["xl/styles.xml"] = strToU8(`<styleSheet xmlns="${namespace}">
    <dxfs count="1"><dxf><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs>
  </styleSheet>`);
  parts["xl/worksheets/sheet1.xml"] = strToU8(`<worksheet xmlns="${namespace}">
    <sheetData><row r="1"><c r="A1"><v>42</v></c></row></sheetData>
    <conditionalFormatting sqref="A1">
      <cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>0</formula></cfRule>
    </conditionalFormatting>
  </worksheet>`);

  const imported = Workbook.fromBytesForViewer(zipSync(parts));
  t.after(() => imported.free());
  const restored = Workbook.fromSnapshot(imported.exportSnapshot());
  t.after(() => restored.free());
  const exported = unzipSync(restored.saveXlsxBytes());
  const styles = strFromU8(exported["xl/styles.xml"]);
  const differentialFill = styles.match(/<dxf>.*?<patternFill\b[^>]*>(.*?)<\/patternFill>/s)?.[1];
  assert.ok(differentialFill);
  assert.match(differentialFill, /<bgColor\b[^>]*\brgb="FFFFC7CE"/);
  assert.doesNotMatch(differentialFill, /<fgColor\b|\bindexed="64"/);
  assert.match(strFromU8(exported["xl/worksheets/sheet1.xml"]), /<cfRule\b[^>]*\bdxfId="0"/);
});
