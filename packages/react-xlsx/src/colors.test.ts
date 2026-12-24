import assert from "node:assert/strict";
import test from "node:test";
import { buildThemePaletteFromHex, resolveWorkbookColor, resolveWorkbookFillColor, resolveWorkbookFillStyle } from "./colors.ts";

const themePalette = { colorsByIndex: { 0: "#ffffff", 1: "#000000", 4: "#4f81bd" } };

test("resolves theme colors in the shape getCellStyleAt returns", () => {
  assert.equal(resolveWorkbookColor({ colorType: "theme", themeIndex: 4, tint: 0 }, themePalette), "#4f81bd");
  assert.equal(
    resolveWorkbookFillColor({ fillType: "solid", color: { colorType: "theme", themeIndex: 4, tint: 0 } }, themePalette),
    "#4f81bd"
  );
});

test("applies the tint the same way for both theme color shapes", () => {
  assert.equal(resolveWorkbookColor({ colorType: "theme", themeIndex: 4, tint: 0.8 }, themePalette), "#dce6f2");
  assert.equal(resolveWorkbookColor({ theme: 4, tint: 0.8 }, themePalette), "#dce6f2");
});

test("builds a theme palette from the engine's themePalette hex list", () => {
  const palette = buildThemePaletteFromHex(["FFFFFF", "000000", "EEECE1", "1F497D", "4F81BD", "C0504D"]);

  assert.equal(palette.colorsByIndex[0], "#ffffff");
  assert.equal(palette.colorsByIndex[4], "#4f81bd");
  assert.equal(resolveWorkbookColor({ theme: 4, tint: 0.8 }, palette), "#dce6f2");
});

test("turns linear gradient fills clockwise from left to right, as Excel does", () => {
  const cssAngle = (degree?: number, key: "angle" | "degree" = "degree") => {
    const { backgroundImage } = resolveWorkbookFillStyle({
      fillType: "gradient",
      [key]: degree,
      stops: [
        { position: 0, color: { rgb: "FFFFFFFF" } },
        { position: 1, color: { rgb: "FF0000FF" } }
      ]
    });
    return /^linear-gradient\((.+)deg, #ffffff 0%, #0000ff 100%\)$/.exec(backgroundImage ?? "")?.[1];
  };

  assert.equal(cssAngle(), "90"); // left to right
  assert.equal(cssAngle(0), "90");
  assert.equal(cssAngle(45), "135"); // top left to bottom right
  assert.equal(cssAngle(90), "180"); // top to bottom
  assert.equal(cssAngle(180), "270"); // right to left
  assert.equal(cssAngle(270), "360"); // bottom to top
  assert.equal(cssAngle(90, "angle"), "180"); // the shape getCellStyleAt returns
});
