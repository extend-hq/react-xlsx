import assert from "node:assert/strict";
import test from "node:test";
import { fitNumericCellText, resolveCellTextClipOverscan } from "./cell-text-clip.ts";

const measure = (value: string) => value.length * 7;

test("formatted amounts and dates show as many hashes as fit, then reappear at full width", () => {
  for (const text of ["12,345.67 USD", "2026-05-01 14:00", "0.000000000"]) {
    assert.equal(fitNumericCellText(text, 58, measure), "########");
    assert.equal(fitNumericCellText(text, measure(text) - 1, measure), "#".repeat(text.length - 1));
    assert.equal(fitNumericCellText(text, measure(text), measure), text);
  }
});

test("overflow uses the measured hash width and keeps intentionally hidden numbers blank", () => {
  const proportional = (text: string) => text === "#" ? 9 : measure(text);
  assert.equal(fitNumericCellText("123456", 41, proportional), "####");
  assert.equal(fitNumericCellText("123456", 3, proportional), "#");
  assert.equal(fitNumericCellText("", 0, proportional), "");
});

test("General reduces precision and tries scientific notation before showing hashes", () => {
  assert.equal(fitNumericCellText("1.3333333333", 35, measure, 4 / 3), "1.333");
  assert.equal(fitNumericCellText("1234,567", 42, measure, 1234.567, "de-DE"), "1234,6");
  assert.equal(fitNumericCellText("123456789", 56, measure, 123456789), "1.23E+08");
  assert.equal(fitNumericCellText("1.23457E+13", 35, measure, 12345678912345), "1E+13");
  assert.equal(fitNumericCellText("123456789", 28, measure, 123456789), "####");
});

test("wrapped text cannot overscan into adjacent rows", () => {
  assert.deepEqual(resolveCellTextClipOverscan(2.5, true), {
    horizontal: 2.5,
    vertical: 0
  });
});

test("single-line text retains glyph overscan in both directions", () => {
  assert.deepEqual(resolveCellTextClipOverscan(2.5, false), {
    horizontal: 2.5,
    vertical: 2.5
  });
});
