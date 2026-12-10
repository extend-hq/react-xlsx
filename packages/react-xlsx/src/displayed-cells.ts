import { clipboardNumberFormat, isDateStyle, type ClipboardRawValue } from "./clipboard-cells.ts";
import type { XlsxDisplayedCell, XlsxDisplayedCellFormatter } from "./types";

export type DisplayedCellInput = Pick<XlsxDisplayedCell, "col" | "formatted" | "formula" | "raw" | "row">;

/**
 * The stored value to report for a cell. A formula the engine cannot evaluate displays the
 * result saved in the file, so that saved text stands in for the engine's error.
 */
export function savedResultRaw(
  raw: ClipboardRawValue,
  formula: string | null,
  formatted: string,
  cachedFormulaValue: string | undefined
): ClipboardRawValue {
  return typeof raw === "string" && formula !== null && formatted === cachedFormulaValue ? formatted : raw;
}

/**
 * The text a cell shows: the host's `formatDisplayedCell` choice, or the text Excel's number
 * format produced. Empty cells stay empty and never reach the formatter.
 */
export function displayedCellText(
  formatDisplayedCell: XlsxDisplayedCellFormatter | undefined,
  cell: DisplayedCellInput,
  style: unknown,
  sheet: { name: string; workbookSheetIndex: number } | null | undefined
): string {
  if (!formatDisplayedCell || (cell.raw === null && cell.formatted === "")) return cell.formatted;
  // Callers without type checking may return a number, or nothing to keep Excel's text.
  const text: unknown = formatDisplayedCell({
    ...cell,
    isDate: typeof cell.raw === "number" && isDateStyle(style),
    numberFormat: clipboardNumberFormat(style)?.formatString?.trim() || null,
    sheetName: sheet?.name ?? "",
    workbookSheetIndex: sheet?.workbookSheetIndex ?? -1
  });
  return text === null || text === undefined ? cell.formatted : String(text);
}
