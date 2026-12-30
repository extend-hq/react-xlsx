import type { XlsxConditionalFormatValueObject } from "./types";

/**
 * Turns a color scale, data bar or icon set threshold into a number.
 * `sortedValues` holds the numbers in the rule's range in ascending order.
 */
export function resolveConditionalRuleThreshold(
  threshold: XlsxConditionalFormatValueObject | undefined,
  sortedValues: ArrayLike<number>
) {
  if (!threshold) {
    return null;
  }

  const fallbackValue = typeof threshold.value === "number" ? threshold.value : null;
  const thresholdType = threshold.type.trim().toLowerCase();
  if (thresholdType === "num" || thresholdType === "formula") {
    return fallbackValue;
  }

  if (sortedValues.length === 0) {
    return fallbackValue;
  }

  const minValue = sortedValues[0];
  const maxValue = sortedValues[sortedValues.length - 1];
  if (thresholdType === "min") {
    return minValue;
  }
  if (thresholdType === "max") {
    return maxValue;
  }
  // Excel's automatic data bar axis anchors the scale at zero: the minimum is
  // zero unless the range holds negative values and the maximum is zero unless
  // it holds positive values, so all-positive data gets bars proportional to
  // the cell value rather than to its distance from the smallest value.
  if (thresholdType === "automin" || thresholdType === "automaticmin") {
    return Math.min(0, minValue);
  }
  if (thresholdType === "automax" || thresholdType === "automaticmax") {
    return Math.max(0, maxValue);
  }

  if (thresholdType === "percent" && fallbackValue !== null) {
    return minValue + (maxValue - minValue) * (fallbackValue / 100);
  }
  // A percentile is a rank among the values, interpolated like PERCENTILE.INC,
  // so one outlier doesn't move it the way it moves a percent.
  if (thresholdType === "percentile" && fallbackValue !== null) {
    const rank = (sortedValues.length - 1) * Math.max(0, Math.min(1, fallbackValue / 100));
    const lower = sortedValues[Math.floor(rank)];
    return lower + (sortedValues[Math.ceil(rank)] - lower) * (rank % 1);
  }

  return fallbackValue;
}
