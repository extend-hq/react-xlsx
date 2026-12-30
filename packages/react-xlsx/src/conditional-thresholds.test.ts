import assert from "node:assert/strict";
import test from "node:test";
import { resolveConditionalRuleThreshold } from "./conditional-thresholds.ts";

const outlier = [1, 2, 3, 4, 5, 6, 7, 8, 9, 1000];

test("a percentile is a rank among the values", () => {
  const percentile = (value: number, values = outlier) =>
    resolveConditionalRuleThreshold({ type: "percentile", value }, values);
  assert.equal(percentile(0), 1);
  assert.equal(percentile(50), 5.5);
  assert.equal(percentile(100), 1000);
  assert.equal(percentile(25, [10, 20, 30, 40, 50]), 20);
  assert.equal(percentile(50, [7]), 7);
});

test("a percent is a share of the distance from the lowest to the highest value", () => {
  // The example [MS-XLS] 2.5.39 gives: 10 percent of 1 to 10 is 1.9.
  assert.equal(resolveConditionalRuleThreshold({ type: "percent", value: 10 }, [1, 4, 10]), 1.9);
  assert.equal(resolveConditionalRuleThreshold({ type: "percent", value: 50 }, outlier), 500.5);
});

test("the lowest and highest value come from ranges of any size", () => {
  const values = Float64Array.from({ length: 300_000 }, (_, index) => index);
  assert.equal(resolveConditionalRuleThreshold({ type: "min" }, values), 0);
  assert.equal(resolveConditionalRuleThreshold({ type: "max" }, values), 299_999);
  assert.equal(resolveConditionalRuleThreshold({ type: "autoMin" }, values), 0);
});
