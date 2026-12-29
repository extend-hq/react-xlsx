import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import test from "node:test";
import { initSync, Workbook } from "./duke-sheets/generated/duke_sheets_wasm.js";
import { getCellValueInfo } from "./cell-alignment.ts";
import { applyNumberFormatColor, resolveNumberFormatColor } from "./number-format-color.ts";

initSync({
  module: readFileSync(new URL("./duke-sheets/generated/duke_sheets_wasm_bg.wasm", import.meta.url))
});

const RED = "#ff0000";
const BLUE = "#0000ff";

test("colours the cells of the reported workbook", () => {
  assert.equal(resolveNumberFormatColor("#,##0;[Red]-#,##0", -450), RED);
  assert.equal(resolveNumberFormatColor("#,##0_);[Red](#,##0)", -450), RED);
  assert.equal(resolveNumberFormatColor("[Blue]0;[Red]-0", 450), BLUE);
  assert.equal(resolveNumberFormatColor("[Blue]0;[Red]-0", 0), BLUE);
  assert.equal(resolveNumberFormatColor("#,##0;[Red]-#,##0", 450), undefined);
});

test("ignores brackets that are not a colour, and text that looks like one", () => {
  for (const format of ["General", "0", "[$-409]d-mmm", "[$€-2] 0", "[h]:mm", '"[Red]"0', "\\[Red]0", "[Color0]0", "[Color57]0", "", null, undefined]) {
    assert.equal(resolveNumberFormatColor(format, 5), undefined, String(format));
  }
  assert.equal(resolveNumberFormatColor('0" ;"_;\\;*;;[Red]-0', -1), RED);
  assert.equal(resolveNumberFormatColor('0" ;"_;\\;*;;[Red]-0', 1), undefined);
  assert.equal(resolveNumberFormatColor("[$-409][RED][>5]0", 6), RED);
});

test("uses the fourth section, or one with @, for text only", () => {
  assert.equal(resolveNumberFormatColor("0;-0;0;[Blue]@", null), BLUE);
  assert.equal(resolveNumberFormatColor('0;-0;0;[Blue]"n/a"', null), BLUE);
  assert.equal(resolveNumberFormatColor("[Red]@", null), RED);
  assert.equal(resolveNumberFormatColor("[Red]0;[Red]-0", null), undefined);
  assert.equal(resolveNumberFormatColor("0;[Blue]@", -1), undefined);
});

test("picks the section that the text comes from", () => {
  const workbook = new Workbook();
  const sheet = workbook.getSheet(0);
  // Each section shows its own letter and has its own colour.
  const formats = [
    '[Red]"a"0',
    '[Red]"a"0;[Blue]"b"0',
    '[Red]"a"0;[Blue]"b"0;[Green]"c"0',
    '[Red][>100]"a"0;[Blue]"b"0',
    '[Red][>=100]"a"0;[Blue][<=-100]"b"0;[Green]"c"0',
    '[Red][<0]"a"0;[Blue][=0]"b"0;[Green]"c"0'
  ];
  const letters: Record<string, string> = { a: RED, b: BLUE, c: "#00ff00" };
  try {
    formats.forEach((formatString, row) => {
      sheet.setCellStyleAt(row, 0, { numberFormat: { formatString } });
      for (const value of [-250, -100, -0.2, 0, 0.2, 100, 250]) {
        sheet.setCell(`A${row + 1}`, value);
        const text = sheet.getFormattedValueAt(row, 0);
        assert.equal(resolveNumberFormatColor(formatString, value), letters[/[abc]/.exec(text)![0]], `${formatString} ${value} ${text}`);
      }
    });
  } finally {
    sheet.free();
    workbook.free();
  }
});

test("has the engine's default palette, and Excel's last eight colours that the engine lacks", () => {
  const last = [49, 50, 51, 52, 53, 54, 55, 56].map(number => resolveNumberFormatColor(`[Color${number}]0`, 1));
  assert.deepEqual(last, ["#003366", "#339966", "#003300", "#333300", "#993300", "#993366", "#333399", "#333333"]);
  const workbook = new Workbook();
  try {
    for (let number = 1; number <= 48; number += 1) {
      const color = workbook.resolveColor({ colorType: "indexed", index: number + 7 });
      assert.equal(resolveNumberFormatColor(`[Color${number}]0`, 1), `#${color?.replace(/^#/, "").slice(-6).toLowerCase()}`, String(number));
    }
  } finally {
    workbook.free();
  }
});

test("puts the colour over the font colour, but not over a conditional format's", () => {
  const workbook = new Workbook();
  const sheet = workbook.getSheet(0);
  try {
    // 38 is the built-in #,##0_);[Red](#,##0).
    sheet.setCell("A1", -450);
    sheet.setCellStyleAt(0, 0, { font: { bold: true, color: { hex: "#112233" } }, numberFormat: { formatType: "builtin", id: 38 } });
    const style = sheet.getCellStyleAt(0, 0);
    const value = getCellValueInfo(sheet, 0, 0);
    const colored = applyNumberFormatColor(style, null, style.numberFormat, value)!.font as Record<string, unknown>;
    assert.deepEqual([colored.color, colored.bold], [{ rgb: RED }, true]);
    assert.equal(applyNumberFormatColor(style, { font: { color: { rgb: "#00ff00" } } }, style.numberFormat, value), style);
    assert.notEqual(applyNumberFormatColor(style, { font: { bold: true } }, style.numberFormat, value), style);
    sheet.setCell("A1", 450);
    assert.equal(applyNumberFormatColor(style, null, style.numberFormat, getCellValueInfo(sheet, 0, 0)), style);
    const text = { formatString: "0;0;0;[Blue]@" };
    assert.deepEqual(applyNumberFormatColor(null, null, text, { generalAlignment: "left" }), { font: { color: { rgb: BLUE } } });
    // TRUE, FALSE and errors
    assert.equal(applyNumberFormatColor(null, null, text, { generalAlignment: "center" }), null);
  } finally {
    sheet.free();
    workbook.free();
  }
});
