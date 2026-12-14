import assert from "node:assert/strict";
import test from "node:test";
import { coversRows, growScrollDisplayLimit, minimumVisibleExtent, resolveCanvasScrollAxis, viewportRowWindows } from "./scroll-display-limit.ts";

for (const { axis, initial, growth, maximum } of [
  { axis: "rows", initial: 200, growth: 200, maximum: 450 },
  { axis: "columns", initial: 26, growth: 26, maximum: 65 }
]) {
  test(`read-only ${axis} stop growing after repeated scrolling reaches the limit`, () => {
    let current = initial;
    assert.equal(growScrollDisplayLimit(current, growth, maximum, true), initial + growth);
    for (let scroll = 0; scroll < 20; scroll += 1) {
      current = growScrollDisplayLimit(current, growth, maximum, true);
      assert.ok(current <= maximum);
    }
    assert.equal(current, maximum);
  });

  test(`editable ${axis} continue growing past the populated range`, () => {
    assert.equal(growScrollDisplayLimit(maximum, growth, maximum, false), maximum + growth);
  });
}

test("an expanded read-only grid holds its limit instead of shrinking", () => {
  assert.equal(growScrollDisplayLimit(1000, 200, 450, true), 1000);
});

test("read-only rows keep a drawing anchored below the populated range in view", () => {
  assert.equal(growScrollDisplayLimit(546, 200, 221, true), 546);
});

test("opening a worksheet with hidden leading rows still exposes visible headers", () => {
  assert.equal(minimumVisibleExtent(3, [0, 1, 2, 3, 5, 10], 20), 8);
  assert.equal(minimumVisibleExtent(3, [3, 4], 20), 3);
  assert.equal(minimumVisibleExtent(3, [0, 1, 2, 3], 5), 5);
  assert.equal(minimumVisibleExtent(3, [0, 1, 2, 3, 4], 5), 3);
});

test("canvas repaint thresholds shrink with the space remaining after headers and frozen cells", () => {
  for (const [viewport, frozenEnd, buffer] of [[120, 24, 96], [215, 124, 91], [320, 319, 1]]) {
    const axis = resolveCanvasScrollAxis(viewport, frozenEnd);
    assert.equal(axis.buffer, buffer);
    assert.ok(axis.syncThreshold > 0 && axis.syncThreshold < buffer);
  }
});

test("canvas scrolling preserves the full buffer on large axes and ignores an empty axis", () => {
  assert.deepEqual(resolveCanvasScrollAxis(900, 40), { size: 860, buffer: 480, syncThreshold: 384 });
  assert.deepEqual(resolveCanvasScrollAxis(20, 24), { size: 0, buffer: 0, syncThreshold: Infinity });
});

test("row reads skip the gap between pinned rows and the viewport", () => {
  const windows = viewportRowWindows([0, 1, 900000, 900001], 48);
  assert.deepEqual(windows, [
    { startRow: 0, endRow: 49 },
    { startRow: 899952, endRow: 900049 }
  ]);
  assert.ok(coversRows(windows, 0, 1));
  assert.ok(coversRows(windows, 899980, 900010));
  assert.ok(!coversRows(windows, 1000));
  assert.ok(!coversRows(windows, 1, 900000));
});

test("nearby rows share a single read without fetching duplicates", () => {
  assert.deepEqual(viewportRowWindows([], 2), []);
  assert.deepEqual(viewportRowWindows([0, 0, 4, 9, 21], 2), [
    { startRow: 0, endRow: 11 },
    { startRow: 19, endRow: 23 }
  ]);
});
