import assert from "node:assert/strict";
import test from "node:test";
import { buildConditionalIcon } from "./conditional-icons.ts";

// iconId 0 is the icon for the lowest threshold, so each list runs from the
// lowest values to the highest, the way Excel shows them.
const iconsFor = (iconSet: string, count: number) =>
  Array.from({ length: count }, (_, iconId) => buildConditionalIcon(iconSet, iconId));

test("traffic lights go from red to green", () => {
  for (const iconSet of ["3TrafficLights1", "3TrafficLights2"]) {
    assert.deepEqual(
      iconsFor(iconSet, 3).map((icon) => icon?.backgroundColor),
      ["#ef4444", "#facc15", "#22c55e"],
      iconSet
    );
  }
  assert.deepEqual(
    iconsFor("4TrafficLights", 4).map((icon) => icon?.backgroundColor),
    ["#111827", "#ef4444", "#facc15", "#22c55e"]
  );
});

test("red to black circles start at black", () => {
  assert.deepEqual(
    iconsFor("4RedToBlack", 4).map((icon) => icon?.backgroundColor),
    ["#111827", "#9ca3af", "#fca5a5", "#ef4444"]
  );
});

test("symbols go from a red cross to a green tick in their own colour", () => {
  for (const iconSet of ["3Symbols", "3Symbols2"]) {
    assert.deepEqual(
      iconsFor(iconSet, 3).map((icon) => [icon?.glyph, icon?.color]),
      [["×", "#dc2626"], ["!", "#ca8a04"], ["✓", "#16a34a"]],
      iconSet
    );
  }
});

test("signs go from a red diamond to a green circle", () => {
  const [diamond, triangle, circle] = iconsFor("3Signs", 3);
  assert.deepEqual([diamond?.glyph, diamond?.color], ["◆", "#dc2626"]);
  assert.deepEqual([triangle?.glyph, triangle?.color], ["▲", "#ca8a04"]);
  assert.equal(circle?.glyph, undefined);
  assert.equal(circle?.backgroundColor, "#22c55e");
});

test("arrows go from a red down arrow to a green up arrow", () => {
  // The arrow shape points left, so 90 is up, 180 is right and -90 is down.
  const red = "#dc2626";
  const yellow = "#ca8a04";
  const green = "#16a34a";
  assert.deepEqual(
    iconsFor("3Arrows", 3).map((icon) => [icon?.color, icon?.rotationDeg]),
    [[red, -90], [yellow, 180], [green, 90]]
  );
  assert.deepEqual(
    iconsFor("4Arrows", 4).map((icon) => [icon?.color, icon?.rotationDeg]),
    [[red, -90], [yellow, -135], [yellow, 135], [green, 90]]
  );
  assert.deepEqual(
    iconsFor("5Arrows", 5).map((icon) => [icon?.color, icon?.rotationDeg]),
    [[red, -90], [yellow, -135], [yellow, 180], [yellow, 135], [green, 90]]
  );
  assert.deepEqual(
    iconsFor("3ArrowsGray", 3).map((icon) => [icon?.color, icon?.rotationDeg]),
    [["#9ca3af", -90], ["#9ca3af", 180], ["#9ca3af", 90]]
  );
});
