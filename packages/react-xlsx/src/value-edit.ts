import { strFromU8 } from "fflate";
import type { Workbook } from "./duke-sheets/generated/duke_sheets_wasm.js";
import { parseXlsxRange } from "./range-reference.ts";
import type { XlsxCellAddress, XlsxParsedRange, XlsxSheetData } from "./types";
import { parseWorkbookXml } from "./workbook-xml.ts";

export type ValueEdit = XlsxCellAddress & { workbookSheetIndex: number };

export function workbookHasFormulas(workbook: Workbook) {
  for (let index = 0; index < workbook.sheetCount; index++) {
    const sheet = workbook.getSheet(index);
    try {
      if (sheet.formulaCount !== 0) return true;
    } finally {
      sheet.free();
    }
  }
  return false;
}

export function preservesSheetBounds(
  sheet: Pick<XlsxSheetData, "minUsedRow" | "minUsedCol" | "maxUsedRow" | "maxUsedCol">,
  { row, col }: XlsxCellAddress,
  before: unknown,
  after: unknown
) {
  if (row < sheet.minUsedRow || row > sheet.maxUsedRow || col < sheet.minUsedCol || col > sheet.maxUsedCol) {
    return false;
  }
  // An interior edit cannot move an edge. At the edge both values must be populated.
  return (row > sheet.minUsedRow && row < sheet.maxUsedRow && col > sheet.minUsedCol && col < sheet.maxUsedCol)
    || (before != null && before !== "" && after != null && after !== "");
}

const chartReferences = new WeakMap<Uint8Array, XlsxParsedRange[] | null>();

function readChartRanges(bytes: Uint8Array) {
  const ranges: XlsxParsedRange[] = [];
  try {
    const document = parseWorkbookXml(strFromU8(bytes));
    for (const node of Array.from(document.getElementsByTagName("*"))) {
      if (node.localName === "pivotSource") return null;
      if (node.localName !== "f") continue;
      const reference = parseXlsxRange(node.textContent ?? "");
      // A name, external reference or expression can depend on cells outside a direct range.
      if (!reference) return null;
      ranges.push(reference);
    }
  } catch {
    return null;
  }
  return ranges;
}

export function chartMayReadCell(
  bytes: Uint8Array,
  chartSheetIndex: number,
  sheet: Pick<XlsxSheetData, "name" | "workbookSheetIndex">,
  cell: XlsxCellAddress
) {
  let ranges = chartReferences.get(bytes);
  if (ranges === undefined) {
    ranges = readChartRanges(bytes);
    chartReferences.set(bytes, ranges);
  }
  return ranges === null || ranges.some(({ sheetName, range: { start, end } }) => (
    (sheetName ? sheetName.toLowerCase() === sheet.name.toLowerCase() : chartSheetIndex === sheet.workbookSheetIndex)
    && cell.row >= start.row && cell.row <= end.row && cell.col >= start.col && cell.col <= end.col
  ));
}
