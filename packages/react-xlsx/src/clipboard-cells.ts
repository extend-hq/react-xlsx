import type { Worksheet } from "./duke-sheets/generated/duke_sheets_wasm.js";
import { moveFormulaReferences } from "./formula-references.ts";
import type { XlsxCellAddress, XlsxCopiedCell, XlsxCopiedCellFormatter } from "./types";

/** A cell's stored value, as opposed to the text its number format displays. */
export type ClipboardRawValue = string | number | boolean | null;

export type ClipboardNumberFormat = {
  formatString?: string;
  formatType?: string;
  id?: number;
  isDateFormat?: boolean;
};

const GENERAL_FORMAT: ClipboardNumberFormat = { formatType: "builtin", id: 0 };

/** Reads the stored value of a cell; for formula cells, the calculated result. */
export function readClipboardRawValue(worksheet: Worksheet, row: number, col: number, hasFormula: boolean): ClipboardRawValue {
  const value = hasFormula ? worksheet.getCalculatedValueAt(row, col) : worksheet.getCellAt(row, col);
  try {
    if (value.is_empty) return null;
    if (value.is_error) return value.asError() ?? null;
    const js: unknown = value.toJs();
    return typeof js === "number" || typeof js === "boolean" || typeof js === "string" ? js : value.toString();
  } finally {
    value.free();
  }
}

function numberFormatKey(format: ClipboardNumberFormat | null | undefined) {
  const formatString = format?.formatString?.trim() ?? "";
  if ((format?.id ?? 0) === 0 && (!formatString || formatString.toLowerCase() === "general")) return "";
  return `${format?.id ?? ""}:${formatString}`;
}

/** The number format to carry on the clipboard, or null for General. */
export function clipboardNumberFormat(style: unknown): ClipboardNumberFormat | null {
  const format = (style as { numberFormat?: ClipboardNumberFormat } | null | undefined)?.numberFormat;
  return format && numberFormatKey(format) ? format : null;
}

function isRawValue(value: unknown): value is ClipboardRawValue {
  return value === null || typeof value === "string" || typeof value === "boolean"
    || (typeof value === "number" && Number.isFinite(value));
}

/**
 * Reads a cell of a structured clipboard payload, which any page can write. Payloads from
 * older versions carry only display text and no number format; numberFormat is then
 * undefined, meaning the target cell's format is left alone.
 */
export function readPayloadCell(cell: unknown): { numberFormat: ClipboardNumberFormat | null | undefined; value: string | number | boolean } {
  const fields = cell && typeof cell === "object" ? cell as Record<string, unknown> : {};
  const value = "raw" in fields && isRawValue(fields.raw) ? fields.raw ?? "" : String(fields.value ?? "");
  return { numberFormat: "numberFormat" in fields ? parseClipboardNumberFormat(fields.numberFormat) : undefined, value };
}

/** The formula a structured payload's cell puts in `to`: a copied one moves its references, a cut one keeps them. */
export function pastedFormula(cell: { formula: string; from?: unknown }, to: XlsxCellAddress): string {
  const { row, col } = (cell.from ?? {}) as Partial<XlsxCellAddress>;
  return Number.isInteger(row) && Number.isInteger(col)
    ? moveFormulaReferences(cell.formula, { row: row!, col: col! }, to)
    : cell.formula;
}

function parseClipboardNumberFormat(value: unknown): ClipboardNumberFormat | null {
  if (!value || typeof value !== "object") return null;
  const { formatString, formatType, id, isDateFormat } = value as Record<string, unknown>;
  const format: ClipboardNumberFormat = {};
  if (typeof formatString === "string") format.formatString = formatString;
  if (typeof formatType === "string") format.formatType = formatType;
  if (typeof id === "number" && Number.isInteger(id) && id >= 0) format.id = id;
  if (typeof isDateFormat === "boolean") format.isDateFormat = isDateFormat;
  return numberFormatKey(format) ? format : null;
}

/** Sets a cell's number format (null: General), leaving the rest of its style and unchanged cells alone. */
export function setNumberFormatAt(worksheet: Worksheet, row: number, col: number, format: ClipboardNumberFormat | null) {
  const style = worksheet.getCellStyleAt(row, col) as { numberFormat?: ClipboardNumberFormat } | null | undefined;
  if (numberFormatKey(style?.numberFormat) === numberFormatKey(format)) return;
  // setCellStyleAt patches: fields left out keep their current values.
  worksheet.setCellStyleAt(row, col, { numberFormat: format ?? GENERAL_FORMAT });
}

/** Whether a cell with this style shows its number as a date or time. */
export function isDateStyle(style: unknown): boolean {
  return (style as { numberFormat?: ClipboardNumberFormat } | null | undefined)?.numberFormat?.isDateFormat === true;
}

/**
 * The stored value of a cell from a worker row batch, which carries the displayed text and, for
 * numbers, the number behind it.
 */
export function workerRowRawValue(cell: { generalAlignment?: unknown; numericValue?: unknown }, text: string): ClipboardRawValue {
  if (typeof cell.numericValue === "number") return cell.numericValue;
  if (!text) return null;
  // The batch has no value type; booleans are the centered cells that read TRUE or FALSE.
  if (cell.generalAlignment === "center" && (text === "TRUE" || text === "FALSE")) return text === "TRUE";
  return text;
}

/** The text a cell puts on the clipboard: the formatter's choice, or the text it displays. */
export function copiedCellText(
  formatCell: XlsxCopiedCellFormatter | undefined,
  cell: Omit<XlsxCopiedCell, "isDate">,
  style: unknown
): string {
  if (!formatCell) return cell.formatted;
  // Callers without type checking may return a number, or nothing to keep the displayed text.
  const text: unknown = formatCell({ ...cell, isDate: typeof cell.raw === "number" && isDateStyle(style) });
  return text === null || text === undefined ? cell.formatted : String(text);
}
