import type { Workbook } from "../duke-sheets/generated/duke_sheets_wasm.js";
import { getFormulaReferences } from "../formula-references.ts";
import { cellAddressToA1 } from "../range-reference.ts";
import { rect } from "./commands.ts";
import { readPivotTables } from "../pivots.ts";

export function inspectWorkbook(book: Workbook, sheet: string, range?: string) {
  const index = book.sheetNames.indexOf(sheet);
  if (index < 0) throw new Error("Unknown worksheet.");
  const ws = book.getSheet(index);
  try {
    const bounds = ws.usedRange();
    const used = bounds
      ? cellAddressToA1({ row: bounds[0], col: bounds[1] }) +
        ":" +
        cellAddressToA1({ row: bounds[2], col: bounds[3] })
      : null;
    const details = [];
    if (range) {
      const { start, end } = rect(range, 128);
      for (let row = start.row; row <= end.row; row++)
        for (let col = start.col; col <= end.col; col++) {
          const formula = ws.getFormulaAt(row, col) ?? "";
          details.push({
            address: cellAddressToA1({ row, col }),
            value: ws.getFormattedValueAt(row, col) ?? "",
            formula,
            style: ws.getCellStyleAt(row, col),
            rowHeight: ws.getRowHeight(row),
            columnWidth: ws.getColumnWidth(col),
            hiddenRow: ws.isRowHidden(row),
            hiddenColumn: ws.isColumnHidden(col),
            references: getFormulaReferences(formula.startsWith("=") ? formula : "=" + formula, sheet).map(
              (r) => ({
                sheet: r.sheetName ?? sheet,
                range: cellAddressToA1(r.range.start) + ":" + cellAddressToA1(r.range.end),
              })
            ),
          });
        }
    }
    return {
      sheet,
      sheets: book.sheetNames,
      names: book.namedRanges,
      used,
      freeze: ws.freezePanes,
      merges: ws.mergedRegions,
      tables: ws.tables,
      charts: ws.charts.map(({ name, chart, anchor }) => ({
        name,
        type: chart.chartType,
        title: chart.title,
        series: chart.series.map(({ name, values, categories }) => ({
          name,
          values: values.refType === "formula" ? values.formula : undefined,
          categories: categories?.refType === "formula" ? categories.formula : undefined,
        })),
        anchor,
      })),
      pivots: readPivotTables(book).map(
        ({ name, source, target, outputRange, layout, values, unsupportedFeatures }) => ({
          name,
          source,
          target,
          outputRange,
          layout,
          values,
          unsupportedFeatures,
        })
      ),
      validations: ws.dataValidations,
      conditionalFormats: ws.conditionalFormats,
      details,
    };
  } finally {
    ws.free();
  }
}
