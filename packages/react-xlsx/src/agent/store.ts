import type { XlsxAgentOperation } from "./commands.ts";
import { inspectWorkbook } from "./inspect.ts";
import type { XlsxCellAddress, XlsxCellEdit, XlsxCellRange, XlsxViewerController } from "../types";
import { cellAddressToA1 } from "../range-reference.ts";

export interface XlsxWorkbookState {
  identity: unknown;
  revision: number;
  activeSheet: string | null;
  selection: string | null;
  selections?: string[];
  sheets: Array<{ name: string; used: XlsxCellRange }>;
  readOnly: boolean;
}

export interface XlsxCellInfo {
  value: string;
  formula: string;
  fill?: string;
  numberFormat?: string;
}

export function cellFormatting(
  style: {
    fill?: { fillType?: string; color?: { hex?: string } };
    numberFormat?: { formatString?: string };
  } | null
): Partial<XlsxCellInfo> {
  const hex = style?.fill?.color?.hex;
  const format = style?.numberFormat?.formatString;
  return {
    ...(style?.fill?.fillType === "solid" && hex ? { fill: hex.slice(-6) } : {}),
    ...(format && format !== "General" ? { numberFormat: format } : {}),
  };
}

export type XlsxWorkbookInspection = Partial<ReturnType<typeof inspectWorkbook>> & Record<string, unknown>;

export interface XlsxWorkbookStore {
  createPreview?(): Promise<XlsxWorkbookStore & { dispose(): void }>;
  getState(): XlsxWorkbookState;
  readCell(sheet: string, cell: XlsxCellAddress): Promise<XlsxCellInfo>;
  inspectCell?(sheet: string, cell: XlsxCellAddress): XlsxCellInfo;
  inspect?(sheet: string, range?: string): XlsxWorkbookInspection;
  applyOperations?(
    operations: readonly XlsxAgentOperation[],
    turnId?: string,
    signal?: AbortSignal
  ): void | Promise<void>;
  apply(sheet: string, edits: readonly XlsxCellEdit[], turnId?: string): void;
  reveal?(sheet: string, range: XlsxCellRange): void;
  undo?(): void;
  redo?(): void;
  subscribe?(listener: () => void): () => void;
  getXlsxBytes?(): Promise<Uint8Array | null>;
}

/** Reads the current controller each time a harness calls a tool. */
export function getXlsxEditorStore(current: () => XlsxViewerController): XlsxWorkbookStore {
  let previousSheets: XlsxViewerController["sheets"] | undefined;
  let sheets: XlsxWorkbookState["sheets"] = [];
  let previousSelection: XlsxViewerController["selectionRanges"] | undefined;
  let selections: string[] = [];
  function inspectCell(name: string, cell: XlsxCellAddress) {
    const c = current();
    const sheet = c.sheets.find((s) => s.name === name);
    const worksheet = sheet && c.workbook?.getSheet(sheet.workbookSheetIndex);
    if (!worksheet || c.isLoading) throw new Error("Worksheet unavailable.");
    try {
      const active = c.activeSheet?.name === name;
      const formula = worksheet.getFormulaAt(cell.row, cell.col) ?? "";
      return {
        value: active
          ? c.getCellDisplayValue(cell)
          : worksheet.getFormattedValueAt(cell.row, cell.col) ||
            (formula && sheet.cachedFormulaValues[cellAddressToA1(cell)]) ||
            "",
        formula,
        ...cellFormatting(worksheet.getCellStyleAt(cell.row, cell.col)),
      };
    } finally {
      worksheet.free();
    }
  }
  return {
    inspectCell,
    async createPreview() {
      const c = current();
      const bytes = await c.getXlsxBytes();
      if (!bytes) throw new Error("Workbook unavailable.");
      const { openXlsxAgentWorkbook } = await import("./open.ts");
      return openXlsxAgentWorkbook(bytes, { activeSheet: c.activeSheet?.name, locale: c.locale });
    },
    getState() {
      const c = current();
      if (c.selectionRanges !== previousSelection) {
        previousSelection = c.selectionRanges;
        selections = c.selectionRanges.map(
          ({ start, end }) => cellAddressToA1(start) + ":" + cellAddressToA1(end)
        );
      }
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
        identity: c.workbookIdentity ?? c.workbook ?? c.file ?? c.src,
        revision: c.revision,
        activeSheet: c.activeTab?.kind === "sheet" && !c.isLoading ? c.activeSheet?.name ?? null : null,
        selection: c.selectedRangeAddress,
        selections,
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
      return inspectCell(name, cell);
    },
    inspect(sheet, range) {
      const book = current().workbook;
      if (!book) throw new Error("Workbook unavailable.");
      return inspectWorkbook(book, sheet, range);
    },
    applyOperations(operations, id, signal) {
      return current().applyWorkbookOperations(operations, id, signal);
    },
    apply(sheet, edits, turnId) {
      current().applyCellEdits(sheet, edits, turnId);
    },
    reveal(sheet, range) {
      const c = current();
      if (sheet !== c.activeSheet?.name) throw new Error("Open the target worksheet first.");
      c.revealRange(range);
    },
    subscribe: (listener) => current().subscribeToRevision(listener),
    undo: () => current().undo(),
    redo: () => current().redo(),
    getXlsxBytes: () => current().getXlsxBytes(),
  };
}
