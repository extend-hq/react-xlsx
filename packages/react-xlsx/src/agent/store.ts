import type { XlsxCellAddress, XlsxCellEdit, XlsxCellRange, XlsxViewerController } from "../types";
import { cellAddressToA1 } from "../range-reference.ts";

export interface XlsxWorkbookState {
  identity: unknown;
  revision: number;
  activeSheet: string | null;
  selection: string | null;
  sheets: Array<{ name: string; used: XlsxCellRange }>;
  readOnly: boolean;
}

export interface XlsxWorkbookStore {
  getState(): XlsxWorkbookState;
  readCell(sheet: string, cell: XlsxCellAddress): Promise<{ value: string; formula: string }>;
  apply(sheet: string, edits: readonly XlsxCellEdit[]): void;
}

/** Reads the current controller each time a harness calls a tool. */
export function getXlsxEditorStore(current: () => XlsxViewerController): XlsxWorkbookStore {
  let previousSheets: XlsxViewerController["sheets"] | undefined;
  let sheets: XlsxWorkbookState["sheets"] = [];
  return {
    getState() {
      const c = current();
      if (c.sheets !== previousSheets) {
        previousSheets = c.sheets;
        sheets = c.sheets.map((s) => ({
          name: s.name,
          used: {
            start: { row: Math.max(0, s.minUsedRow), col: Math.max(0, s.minUsedCol) },
            end: { row: Math.max(0, s.maxUsedRow), col: Math.max(0, s.maxUsedCol) },
          },
        }));
      }
      return {
        identity: c.workbook ?? c.file ?? c.src,
        revision: c.revision,
        activeSheet: c.activeTab?.kind === "sheet" && !c.isLoading ? c.activeSheet?.name ?? null : null,
        selection: c.selectedRangeAddress,
        readOnly: c.readOnly || !c.workbook,
        sheets,
      };
    },
    async readCell(name, cell) {
      const c = current();
      const sheet = c.sheets.find((s) => s.name === name);
      if (!sheet || c.isLoading) throw new Error("Worksheet unavailable.");
      if (c.isWorkerBacked && c.getCellSnapshotAsync) {
        const result = await c.getCellSnapshotAsync(sheet.workbookSheetIndex, cell.row, cell.col);
        return { value: result.displayValue, formula: result.formula };
      }
      if (c.activeSheet?.name === name)
        return { value: c.getCellDisplayValue(cell), formula: c.getCellFormula(cell) };
      const worksheet = c.workbook?.getSheet(sheet.workbookSheetIndex);
      if (!worksheet) throw new Error("Worksheet unavailable.");
      const formula = worksheet.getFormulaAt(cell.row, cell.col) ?? "";
      return {
        value:
          worksheet.getFormattedValueAt(cell.row, cell.col) ||
          sheet.cachedFormulaValues[cellAddressToA1(cell)] ||
          "",
        formula,
      };
    },
    apply(sheet, edits) {
      current().applyCellEdits(sheet, edits);
    },
  };
}
