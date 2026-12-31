import type { CellChange } from "./cell-package";
import { preservesSheetBounds, workbookHasFormulas, type ValueEdit } from "./value-edit";
import { addSelectionRange, bandIndices, clipboardBands, resolveFreezePanesCell, withoutHiddenBands } from "./selection-ranges";
import { applyReadOnlyLayout, changedVisibilityRanges, nextVisibleIndex, type ReadOnlySheetLayout } from "./read-only-layout";
import { createMergedRangeLookup } from "./merged-range-lookup";
import { findIntersectingPivot, pivotWorkbook, readPivotTables } from "./pivots";
import type { XlsxPivotChartInput, XlsxPivotSource, XlsxPivotTable, XlsxPivotTableInput, XlsxPivotToggle } from "./pivot-types";
import { configureWorkbookArchiveDecoder, configureWorkbookXmlDecoder, restoreWorkbookXmlRecords } from "./workbook-xml";
import { decodeExcelDrawingClipboard, findDrawingAnchor, imageDrawingClipboard, pasteDrawingClipboard, readBrowserClipboard, type DrawingClipboard } from "./drawing-clipboard";
import { prepareDrawingOrder } from "./drawing-order";
import { chartTypeOptions, chartTypeUnavailable } from "./chart-types";
import { changeWorkbookChartType } from "./chart-type-edit";
import { loadWorkbookImageAssets } from "./workbook-assets";
import { localizeCellNumber } from "./number-locale";
import { resolveMessages } from "./messages";
import { validateCellEdit, writeCellEdit, writeValue, writeFormula, applyInputNumberFormat, coerceUserEnteredValue, getUserEnteredFormula, isTextCell, normalizeFormulaReferences, parseClipboardText, quoteClipboardField } from "./cell-input";
import { clipboardNumberFormat, copiedCellText, pastedFormula, readClipboardRawValue, readPayloadCell, setNumberFormatAt, workerRowRawValue, type ClipboardNumberFormat, type ClipboardRawValue } from "./clipboard-cells";
import { displayedCellText, savedResultRaw } from "./displayed-cells";
import { loadSpreadsheetFonts } from "./spreadsheet-fonts";
import * as React from "react";
import { XlsxFileSizeLimitExceededError } from "./errors";
export { XlsxFileSizeLimitExceededError } from "./errors";
import type { DrawingAnchor as DukeDrawingAnchor, DrawingColor as DukeDrawingColor, DrawingInput as DukeDrawingInput, DrawingRunFont as DukeDrawingRunFont, DrawingText as DukeDrawingText, FormControlDrawing as DukeFormControlDrawing, FormControlKind as DukeFormControlKind, FormControlKindInput as DukeFormControlKindInput, Workbook } from "./duke-sheets/generated/duke_sheets_wasm.js";
import { applyChartSeriesFormula, buildChartSeriesFormula, refreshChartRenderSource, loadWorkbookChartAssets, reusableChartsAfterValueEdit, updateWorkbookChartAnchor, updateWorkbookChartDefinition, type WorkbookChartAssets } from "./charts";
import { resolveWorkbookColor, resolveWorkbookFillStyle } from "./colors";
import { pxToOfficeColumnWidth, pxToSheetColumnWidth, rectToImageAnchor, refreshWorkbookFormControls, resolveContentSheetAxisPixels, resolveWorksheetDefaultColumnWidthPixels, resolveWorksheetDefaultRowHeightPixels, resolveWorksheetMergeMetadata, resolveSheetColumnWidthPixels, resolveRenderedSheetAxisPixels, resolveSheetRowHeightPixels, resizeImageRect, revokeWorkbookImageAssets, updateWorkbookImageAnchor, xlsxAnchorToDukeDrawingAnchor, type WorkbookImageAssets, type WorkbookImageSheetOrigin } from "./images";
import { safeCalculate, tryRecalculate } from "./safe-calculate";
import { moveFormulaReferences } from "./formula-references";
import { cellAddressToA1, parseXlsxRange, XLSX_MAX_COLUMNS, XLSX_MAX_ROWS } from "./range-reference";
import { expandHighlightedRange } from "./range-highlight";
import { getSheetsWasmModule } from "./wasm";
import { XlsxWorkerClient, type WorkerCellSnapshot } from "./worker-client";
import type {
  UseXlsxViewerControllerOptions,
  XlsxChart,
  XlsxChartElementSelection,
  XlsxChartsheet,
  XlsxCellAddress,
  XlsxCellEdit,
  XlsxCellRange,
  XlsxMergeMode,
  XlsxCellStyleColorInput,
  XlsxCellStyleInput,
  XlsxClipboardData,
  XlsxConditionalFormatRule,
  XlsxCopyOptions,
  XlsxDataValidation,
  XlsxDrawingLayout,
  XlsxFormControl,
  XlsxFormControlCaptionInput,
  XlsxFormControlInput,
  XlsxFormControlPatch,
  XlsxFreezePanes,
  XlsxImage,
  XlsxImageRect,
  XlsxImageResizeHandlePosition,
  XlsxHighlightRangeOptions,
  XlsxRangeHighlight,
  XlsxResolvedCellStyle,
  XlsxShape,
  XlsxSheetData,
  XlsxSheetVisibility,
  XlsxSparkline,
  XlsxThemePalette,
  XlsxTable,
  XlsxTableStyleDefinition,
  XlsxTableSortDirection,
  XlsxTableSortState,
  XlsxViewerController,
  XlsxWorkbookTab
} from "./types";

const DEFAULT_ROW_HEIGHT = 24;
const DEFAULT_COL_WIDTH = 80;
const XLSX_MIME_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
const CSV_MIME_TYPE = "text/csv;charset=utf-8";

const MIN_ROW_HEIGHT_PX = 16;
const GRID_HEADER_HEIGHT = 24;
const GRID_ROW_HEADER_WIDTH = 40;
const HISTORY_LIMIT = 100;
const INTERNAL_CLIPBOARD_MIME = "application/x-react-xlsx-range+json";
const DEFAULT_DEFER_LOADING_ABOVE_BYTES = 0;
const DEFAULT_MAX_FILE_SIZE_BYTES = 25 * 1024 * 1024;

const DEFAULT_ZOOM_SCALE = 100;
const MIN_ZOOM_SCALE = 10;
const MAX_ZOOM_SCALE = 400;
const ZOOM_STEP = 10;
const DEFAULT_ZOOM_TAB_KEY = "__default__";

function normalizeWorksheetVisibility(value: unknown): XlsxSheetVisibility {
  return value === "hidden" || value === "veryHidden" ? value : "visible";
}

type IdleRequestHandle = number;

type IdleDeadline = {
  didTimeout: boolean;
  timeRemaining: () => number;
};

type SnapshotHistoryEntry = {
  turnId?: string;
  packageBase?: Uint8Array;
  checkpoint?: boolean;
  kind: "snapshot";
  activeCell: XlsxCellAddress | null;
  activeSheetIndex: number;
  bytes: Uint8Array;
  assets: WorkbookImageAssets | null;
  origins: Array<WorkbookImageSheetOrigin | null>;
  selectionRanges: XlsxCellRange[];
  sortState: XlsxTableSortState | null;
};

type CellMutationState = {
  valueSnapshot?: Uint8Array;
  formula: string | null;
  style: unknown;
  value: unknown;
};

type CellEditHistoryEntry = {
  kind: "cell-edit";
  activeCellAfter: XlsxCellAddress | null;
  activeCellBefore: XlsxCellAddress | null;
  after: CellMutationState;
  before: CellMutationState;
  cell: XlsxCellAddress;
  selectionAfter: XlsxCellRange[];
  selectionBefore: XlsxCellRange[];
  sheetIndex: number;
};

type RangeCellMutation = {
  after: CellMutationState;
  before: CellMutationState;
  cell: XlsxCellAddress;
};

type RangeEditHistoryEntry = {
  turnId?: string;
  kind: "range-edit";
  activeCellAfter: XlsxCellAddress | null;
  activeCellBefore: XlsxCellAddress | null;
  mutations: RangeCellMutation[];
  selectionAfter: XlsxCellRange[];
  selectionBefore: XlsxCellRange[];
  sheetIndex: number;
  sortStateAfter: XlsxTableSortState | null;
  sortStateBefore: XlsxTableSortState | null;
};

function clampZoomScale(zoomScale: number) {
  if (!Number.isFinite(zoomScale)) {
    return DEFAULT_ZOOM_SCALE;
  }

  return Math.min(MAX_ZOOM_SCALE, Math.max(MIN_ZOOM_SCALE, Math.round(zoomScale)));
}

function resolveDefaultZoomScale(activeTab: XlsxWorkbookTab | null, activeSheet: XlsxSheetData | null) {
  if (activeTab?.kind !== "sheet") {
    return DEFAULT_ZOOM_SCALE;
  }

  return clampZoomScale(activeSheet?.zoomScale ?? DEFAULT_ZOOM_SCALE);
}

function resolveWorksheetZoomScale(
  worksheet: ReturnType<Workbook["getSheet"]>,
  sheetState?: Record<string, unknown> | null
) {
  const candidates = [
    typeof sheetState?.zoomScale === "number" ? sheetState.zoomScale : undefined,
    typeof worksheet.zoomScale === "number" ? worksheet.zoomScale : undefined
  ];
  const value = candidates.find((entry): entry is number => typeof entry === "number" && Number.isFinite(entry) && entry > 0);
  return clampZoomScale(value ?? DEFAULT_ZOOM_SCALE);
}

function resolveNextZoomScale(currentZoomScale: number, direction: 1 | -1) {
  if (direction > 0) {
    return Math.min(
      MAX_ZOOM_SCALE,
      currentZoomScale % ZOOM_STEP === 0
        ? currentZoomScale + ZOOM_STEP
        : Math.ceil(currentZoomScale / ZOOM_STEP) * ZOOM_STEP
    );
  }

  return Math.max(
    MIN_ZOOM_SCALE,
    currentZoomScale % ZOOM_STEP === 0
      ? currentZoomScale - ZOOM_STEP
      : Math.floor(currentZoomScale / ZOOM_STEP) * ZOOM_STEP
  );
}

type HistoryEntry = (SnapshotHistoryEntry | CellEditHistoryEntry | RangeEditHistoryEntry) & { changes?: CellChange[] };
type HistoryStack = HistoryEntry[] & { archived?: Map<string, CellChange> | null };

function exportChanges(stack: HistoryStack) {
  const start = stack.map(entry => entry.kind === "snapshot" && entry.checkpoint).lastIndexOf(true);
  const recent = stack.slice(start + 1);
  if ((start < 0 && stack.archived === null) || recent.some(entry => !entry.changes)) return undefined;
  return [...(start < 0 ? stack.archived?.values() ?? [] : []), ...recent.flatMap(entry => entry.changes!)];
}

type ClipboardMatrixCell = {
  colOffset: number;
  formula: string | null;
  /** The copied cell; absent in a cut, whose formulas keep their references, and in payloads written before it was added. */
  from?: XlsxCellAddress;
  /** Source number format; absent in payloads written before it was added. */
  numberFormat?: ClipboardNumberFormat | null;
  /** Stored value; absent in payloads written before it was added. */
  raw?: ClipboardRawValue;
  rowOffset: number;
  /** Formatted display text. */
  value: string;
};

type ClipboardMerge = {
  colSpan: number;
  colOffset: number;
  rowOffset: number;
  rowSpan: number;
};

type ClipboardPayload = {
  cells: ClipboardMatrixCell[];
  cols: number;
  merges: ClipboardMerge[];
  rows: number;
};

function resolveDisplayFileName(src?: string, fileName?: string): string {
  if (typeof fileName === "string" && fileName.trim().length > 0) {
    return fileName.trim();
  }

  if (!src) {
    return "Workbook.xlsx";
  }

  const pathWithoutQuery = src.split("?")[0] ?? "";
  const pathSegments = pathWithoutQuery.split("/");
  const lastSegment = pathSegments[pathSegments.length - 1] ?? "";

  if (!lastSegment) {
    return "Workbook.xlsx";
  }

  try {
    return decodeURIComponent(lastSegment);
  } catch {
    return lastSegment;
  }
}

function resolveSheetDisplayUsedRange(
  usedRange: [number, number, number, number],
  sheetState?: {
    maxContentCol?: number;
    maxContentRow?: number;
    maxHorizontalMergeEndCol?: number;
    maxVerticalMergeEndRow?: number;
    minContentCol?: number;
    minContentRow?: number;
  } | null
): [number, number, number, number] {
  const [minRow, minCol, maxRow, maxCol] = usedRange;
  const maxContentRow = sheetState?.maxContentRow ?? -1;
  const maxContentCol = sheetState?.maxContentCol ?? -1;
  const maxVerticalMergeEndRow = sheetState?.maxVerticalMergeEndRow ?? -1;
  const maxHorizontalMergeEndCol = sheetState?.maxHorizontalMergeEndCol ?? -1;
  const maxMeaningfulRow = Math.max(maxContentRow, maxVerticalMergeEndRow);
  const maxMeaningfulCol = Math.max(maxContentCol, maxHorizontalMergeEndCol);

  if (maxMeaningfulRow < 0 && maxMeaningfulCol < 0) {
    return usedRange;
  }

  return [
    sheetState?.minContentRow !== undefined && sheetState.minContentRow >= 0 ? Math.min(minRow, sheetState.minContentRow) : minRow,
    sheetState?.minContentCol !== undefined && sheetState.minContentCol >= 0 ? Math.min(minCol, sheetState.minContentCol) : minCol,
    maxMeaningfulRow >= 0
      ? (maxContentRow >= 0 ? Math.min(maxRow, maxMeaningfulRow) : Math.max(maxRow, maxMeaningfulRow))
      : maxRow,
    maxMeaningfulCol >= 0
      ? (maxContentCol >= 0 ? Math.min(maxCol, maxMeaningfulCol) : Math.max(maxCol, maxMeaningfulCol))
      : maxCol
  ];
}

function buildSheetList(
  workbook: Workbook,
  sheetStatesByWorkbookSheetIndex?: Array<{
    cellStyleIds?: Record<string, number>;
    autoFilterRanges?: XlsxCellRange[];
    cachedFormulaValues?: Record<string, string>;
    columnWidthCharacterWidthPx?: number;
    colWidthOverridesPx?: Record<number, number>;
    colStyleIds?: Record<number, number>;
    conditionalFormatRules?: XlsxConditionalFormatRule[];
    officeLayout?: XlsxSheetData["officeLayout"];
    defaultColWidthPx?: number;
    defaultRowHeightPx?: number;
    hasHorizontalMerges?: boolean;
    hasVerticalMerges?: boolean;
    maxHorizontalMergeEndCol?: number;
    maxVerticalMergeEndRow?: number;
    maxContentCol?: number;
    maxContentRow?: number;
    minContentCol?: number;
    minContentRow?: number;
    hiddenCols?: number[];
    hiddenRows?: number[];
    rowHeightOverridesPx?: Record<number, number>;
    rowStyleIds?: Record<number, number>;
    showGridLines: boolean;
    sparklines?: XlsxSparkline[];
  } | null>,
  themePalette?: XlsxThemePalette | null,
  styleById?: Record<number, XlsxResolvedCellStyle> | null,
  namedCellStyleByName?: Record<string, XlsxResolvedCellStyle> | null,
  tableStyleByName?: Record<string, XlsxTableStyleDefinition> | null,
  showHiddenSheets = false
): XlsxSheetData[] {
  const sheets: XlsxSheetData[] = [];

  for (let index = 0; index < workbook.sheetCount; index += 1) {
    const worksheet = workbook.getSheet(index);
    const sheetState = sheetStatesByWorkbookSheetIndex?.[index] ?? null;
    const mergeMetadata = resolveWorksheetMergeMetadata(worksheet);
    const effectiveSheetState = {
      ...sheetState,
      ...mergeMetadata
    };
    const defaultColWidthPx = sheetState?.defaultColWidthPx ?? resolveWorksheetDefaultColumnWidthPixels(
      worksheet,
      sheetState?.columnWidthCharacterWidthPx,
      DEFAULT_COL_WIDTH
    );
    const defaultRowHeightPx = sheetState?.defaultRowHeightPx ?? resolveWorksheetDefaultRowHeightPixels(
      worksheet,
      DEFAULT_ROW_HEIGHT
    );
    const visibility = normalizeWorksheetVisibility(worksheet.visibility);
    if (!showHiddenSheets && visibility !== "visible") {
      continue;
    }

    const resolveColumnWidthPx = (col: number) => {
      const width = worksheet.getColumnWidth(col);
      if (width !== undefined && width !== null) {
        return resolveSheetColumnWidthPixels(width, sheetState?.columnWidthCharacterWidthPx);
      }

      return sheetState?.colWidthOverridesPx?.[col] ?? defaultColWidthPx;
    };

    const resolveRowHeightPx = (row: number) => {
      const height = worksheet.getRowHeight(row);
      if (height !== undefined && height !== null) {
        return Math.max(Math.round(height * 1.33), MIN_ROW_HEIGHT_PX);
      }

      return sheetState?.rowHeightOverridesPx?.[row] ?? defaultRowHeightPx;
    };

    const usedRange = worksheet.usedRange() as [number, number, number, number] | null;
    if (!usedRange) {
      sheets.push({
        autoFilterRanges: sheetState?.autoFilterRanges ?? [],
        cachedFormulaValues: sheetState?.cachedFormulaValues ?? {},
        columnWidthCharacterWidthPx: sheetState?.columnWidthCharacterWidthPx,
        colWidthOverridesPx: sheetState?.colWidthOverridesPx ?? {},
        colStyleIds: sheetState?.colStyleIds ?? {},
        conditionalFormatRules: sheetState?.conditionalFormatRules ?? [],
        dataValidations: parseWorksheetDataValidations(worksheet),
        officeLayout: sheetState?.officeLayout,
        defaultColWidthPx,
        defaultRowHeightPx,
        freezePanes: parseWorksheetFreezePanes(worksheet),
        hasHorizontalMerges: mergeMetadata.hasHorizontalMerges,
        hasVerticalMerges: mergeMetadata.hasVerticalMerges,
        maxHorizontalMergeEndCol: mergeMetadata.maxHorizontalMergeEndCol,
        maxVerticalMergeEndRow: mergeMetadata.maxVerticalMergeEndRow,
        mergedRanges: mergeMetadata.mergedRanges,
        hiddenCols: Array.from(worksheet.hiddenColumns),
        hiddenRows: Array.from(worksheet.hiddenRows),
        minUsedCol: -1,
        minUsedRow: -1,
        maxUsedCol: -1,
        maxUsedRow: -1,
        name: worksheet.name,
        visibility,
        namedCellStyleByName: namedCellStyleByName ?? {},
        rowCount: 0,
        colCount: 0,
        rowHeightOverridesPx: sheetState?.rowHeightOverridesPx ?? {},
        rowStyleIds: sheetState?.rowStyleIds ?? {},
        cellStyleIds: sheetState?.cellStyleIds ?? {},
        styleById: styleById ?? {},
        sparklines: sheetState?.sparklines ?? [],
        tableStyleByName: tableStyleByName ?? {},
        visibleRows: [],
        visibleCols: [],
        colWidths: [],
        rowHeights: [],
        showGridLines: sheetState?.showGridLines ?? true,
        themePalette: themePalette ?? { colorsByIndex: {} },
        workbookSheetIndex: index,
        zoomScale: resolveWorksheetZoomScale(worksheet, sheetState)
      });
      continue;
    }

    const [minRow, minCol, maxRow, maxCol] = resolveSheetDisplayUsedRange(usedRange, effectiveSheetState);
    let visibleRowsCache: number[] | null = null;
    let visibleColsCache: number[] | null = null;
    let rowHeightsCache: number[] | null = null;
    let colWidthsCache: number[] | null = null;

    const getVisibleRows = () => {
      if (visibleRowsCache) {
        return visibleRowsCache;
      }

      const nextVisibleRows: number[] = [];
      for (let row = 0; row <= maxRow; row += 1) {
        if (!worksheet.isRowHidden(row)) {
          nextVisibleRows.push(row);
        }
      }

      visibleRowsCache = nextVisibleRows;
      return nextVisibleRows;
    };

    const getVisibleCols = () => {
      if (visibleColsCache) {
        return visibleColsCache;
      }

      const nextVisibleCols: number[] = [];
      for (let col = 0; col <= maxCol; col += 1) {
        if (!worksheet.isColumnHidden(col)) {
          nextVisibleCols.push(col);
        }
      }

      visibleColsCache = nextVisibleCols;
      return nextVisibleCols;
    };

    const getRowHeights = () => {
      if (rowHeightsCache) {
        return rowHeightsCache;
      }

      rowHeightsCache = getVisibleRows().map(resolveRowHeightPx);
      return rowHeightsCache;
    };

    const getColWidths = () => {
      if (colWidthsCache) {
        return colWidthsCache;
      }

      colWidthsCache = getVisibleCols().map(resolveColumnWidthPx);
      return colWidthsCache;
    };

    const sheet: XlsxSheetData = {
      autoFilterRanges: sheetState?.autoFilterRanges ?? [],
      cachedFormulaValues: sheetState?.cachedFormulaValues ?? {},
      columnWidthCharacterWidthPx: sheetState?.columnWidthCharacterWidthPx,
      colWidthOverridesPx: sheetState?.colWidthOverridesPx ?? {},
      colStyleIds: sheetState?.colStyleIds ?? {},
      conditionalFormatRules: sheetState?.conditionalFormatRules ?? [],
      dataValidations: parseWorksheetDataValidations(worksheet),
      officeLayout: sheetState?.officeLayout,
      defaultColWidthPx,
      defaultRowHeightPx,
      freezePanes: parseWorksheetFreezePanes(worksheet),
      hasHorizontalMerges: mergeMetadata.hasHorizontalMerges,
      hasVerticalMerges: mergeMetadata.hasVerticalMerges,
      maxHorizontalMergeEndCol: mergeMetadata.maxHorizontalMergeEndCol,
      maxVerticalMergeEndRow: mergeMetadata.maxVerticalMergeEndRow,
      mergedRanges: mergeMetadata.mergedRanges,
      hiddenCols: Array.from(worksheet.hiddenColumns),
      hiddenRows: Array.from(worksheet.hiddenRows),
      minUsedCol: minCol,
      minUsedRow: minRow,
      maxUsedCol: maxCol,
      maxUsedRow: maxRow,
      name: worksheet.name,
      visibility,
      namedCellStyleByName: namedCellStyleByName ?? {},
      rowHeightOverridesPx: sheetState?.rowHeightOverridesPx ?? {},
      rowStyleIds: sheetState?.rowStyleIds ?? {},
      cellStyleIds: sheetState?.cellStyleIds ?? {},
      showGridLines: sheetState?.showGridLines ?? true,
      styleById: styleById ?? {},
      sparklines: sheetState?.sparklines ?? [],
      tableStyleByName: tableStyleByName ?? {},
      themePalette: themePalette ?? { colorsByIndex: {} },
      workbookSheetIndex: index,
      zoomScale: resolveWorksheetZoomScale(worksheet, sheetState),
      get rowCount() {
        return getVisibleRows().length;
      },
      get colCount() {
        return getVisibleCols().length;
      },
      get visibleRows() {
        return getVisibleRows();
      },
      get visibleCols() {
        return getVisibleCols();
      },
      get colWidths() {
        return getColWidths();
      },
      get rowHeights() {
        return getRowHeights();
      }
    };

    sheets.push(sheet);
  }

  return sheets;
}

function buildVisibleSheetIndexMap(sheets: XlsxSheetData[]) {
  return new Map(sheets.map((sheet, index) => [sheet.workbookSheetIndex, index]));
}

function resolveInheritedCellStyle(sheet: XlsxSheetData | null | undefined, row: number, col: number) {
  if (!sheet) {
    return null;
  }

  const rowStyleId = sheet.rowStyleIds[row];
  if (rowStyleId !== undefined) {
    return sheet.styleById[rowStyleId] ?? null;
  }

  const colStyleId = sheet.colStyleIds[col];
  if (colStyleId !== undefined) {
    return sheet.styleById[colStyleId] ?? null;
  }

  return null;
}

function parseA1CellReference(reference: string): XlsxCellAddress | null {
  const match = /^([A-Z]+)(\d+)$/i.exec(reference.trim());
  if (!match) {
    return null;
  }

  const [, columnPart, rowPart] = match;
  let col = 0;
  for (const char of columnPart.toUpperCase()) {
    col = col * 26 + (char.charCodeAt(0) - 64);
  }

  return {
    col: col - 1,
    row: Number(rowPart) - 1
  };
}

function parseA1RangeReference(reference: string): XlsxCellRange | null {
  const [startRef, endRef = startRef] = reference.split(":");
  const start = parseA1CellReference(startRef ?? "");
  const end = parseA1CellReference(endRef ?? "");
  if (!start || !end) {
    return null;
  }

  return normalizeRange({ start, end });
}

type ResolvedWorkbookReference = {
  range: XlsxCellRange;
  workbookSheetIndex: number;
  worksheet: ReturnType<Workbook["getSheet"]>;
};

function resolveWorkbookReference(
  workbook: Workbook,
  defaultWorkbookSheetIndex: number,
  rawReference: string,
  resolvingNamedRange = false
): ResolvedWorkbookReference | null {
  const reference = rawReference.trim().replace(/^=/, "");
  if (!reference) {
    return null;
  }

  let workbookSheetIndex = defaultWorkbookSheetIndex;
  let rangeReference = reference;
  const bangIndex = reference.lastIndexOf("!");
  if (bangIndex >= 0) {
    let sheetName = reference.slice(0, bangIndex).trim();
    rangeReference = reference.slice(bangIndex + 1).trim();
    if (sheetName.startsWith("'") && sheetName.endsWith("'")) {
      sheetName = sheetName.slice(1, -1).replace(/''/g, "'");
    }
    const resolvedSheetIndex = workbook.sheetIndex(sheetName);
    if (resolvedSheetIndex === undefined) {
      return null;
    }
    workbookSheetIndex = resolvedSheetIndex;
  } else if (!resolvingNamedRange) {
    const namedRange = workbook.getNamedRange(reference);
    if (namedRange) {
      return resolveWorkbookReference(workbook, defaultWorkbookSheetIndex, namedRange, true);
    }
  }

  const range = parseA1RangeReference(rangeReference.replace(/\$/g, ""));
  if (!range || workbookSheetIndex < 0 || workbookSheetIndex >= workbook.sheetCount) {
    return null;
  }

  try {
    return {
      range,
      workbookSheetIndex,
      worksheet: workbook.getSheet(workbookSheetIndex)
    };
  } catch {
    return null;
  }
}

function parseColorHex(hex: string | undefined) {
  const normalized = hex?.replace(/^#/, "");
  return normalized && /^[0-9a-f]{6}$/i.test(normalized)
    ? [0, 2, 4].map((offset) => Number.parseInt(normalized.slice(offset, offset + 2), 16))
    : null;
}

function xlsxColorToDukeColor(color: XlsxCellStyleColorInput | undefined): DukeDrawingColor | undefined {
  if (!color) {
    return undefined;
  }
  const normalizedHex = color.hex?.replace(/^#/, "");
  const colorType = color.colorType
    ?? (normalizedHex?.length === 8 ? "argb" : normalizedHex?.length === 6 ? "rgb" : undefined)
    ?? (color.r !== undefined && color.g !== undefined && color.b !== undefined
      ? color.a !== undefined ? "argb" : "rgb"
      : undefined)
    ?? (color.themeIndex !== undefined ? "theme" : color.paletteIndex !== undefined ? "indexed" : undefined);
  switch (colorType) {
    case "auto":
      return { colorType: "auto" };
    case "rgb": {
      const channels = color.r !== undefined && color.g !== undefined && color.b !== undefined
        ? [color.r, color.g, color.b]
        : parseColorHex(color.hex);
      return channels ? { b: channels[2]!, colorType: "rgb", g: channels[1]!, r: channels[0]! } : undefined;
    }
    case "argb": {
      const normalized = color.hex?.replace(/^#/, "");
      const channels = normalized && /^[0-9a-f]{8}$/i.test(normalized)
        ? [0, 2, 4, 6].map((offset) => Number.parseInt(normalized.slice(offset, offset + 2), 16))
        : color.a !== undefined && color.r !== undefined && color.g !== undefined && color.b !== undefined
          ? [color.a, color.r, color.g, color.b]
          : null;
      return channels
        ? { a: channels[0]!, b: channels[3]!, colorType: "argb", g: channels[2]!, r: channels[1]! }
        : undefined;
    }
    case "theme":
      return color.themeIndex === undefined
        ? undefined
        : { colorType: "theme", index: color.themeIndex, tint: color.tint ?? 0 };
    case "indexed":
      return color.paletteIndex === undefined
        ? undefined
        : { colorType: "indexed", index: color.paletteIndex };
  }
}

function xlsxFontToDukeFont(font: NonNullable<Exclude<XlsxFormControlCaptionInput, string>["runs"][number]["font"]>): DukeDrawingRunFont {
  return {
    bold: font.bold,
    charset: font.charset,
    color: xlsxColorToDukeColor(font.color),
    family: font.family,
    italic: font.italic,
    name: font.name,
    scheme: font.scheme,
    size: font.size,
    strikethrough: font.strikethrough,
    underline: font.underline,
    verticalAlign: font.verticalAlign
  };
}

function xlsxCaptionToDukeText(caption: XlsxFormControlCaptionInput): DukeDrawingText {
  if (typeof caption === "string") {
    return { runs: [{ text: caption }] };
  }
  return {
    horizontalAlignment: caption.horizontalAlignment,
    runs: caption.runs.map((run) => ({
      font: run.font ? xlsxFontToDukeFont(run.font) : undefined,
      text: run.text
    })),
    verticalAlignment: caption.verticalAlignment
  };
}

function xlsxFormControlKindToDukeKind(kind: XlsxFormControlInput["kind"]): DukeFormControlKindInput {
  switch (kind.kind) {
    case "button":
    case "label":
      return { caption: xlsxCaptionToDukeText(kind.caption), kind: kind.kind };
    case "checkbox":
      return { ...kind, caption: xlsxCaptionToDukeText(kind.caption) };
    case "optionButton":
      return { ...kind, caption: xlsxCaptionToDukeText(kind.caption) };
    case "groupBox":
      return { ...kind, caption: xlsxCaptionToDukeText(kind.caption) };
    case "editbox":
      return {
        caption: xlsxCaptionToDukeText(kind.caption),
        kind: "unknown",
        legacyObjectType: kind.legacyObjectType,
        objectType: "EditBox"
      };
    case "unknown":
      return {
        caption: kind.caption ? xlsxCaptionToDukeText(kind.caption) : undefined,
        kind: "unknown",
        legacyObjectType: kind.legacyObjectType,
        objectType: kind.objectType
      };
    default:
      return { ...kind };
  }
}

function dukeFormControlKindToInput(kind: DukeFormControlKind): DukeFormControlKindInput {
  if (kind.kind === "optionButton") {
    return { ...kind, state: kind.state === "checked" ? "checked" : "unchecked" };
  }
  if (kind.kind === "unknown") {
    return {
      caption: kind.caption,
      kind: "unknown",
      legacyObjectType: kind.legacyObjectType,
      objectType: kind.objectType
    };
  }
  return { ...kind };
}

function formControlInputFromDukeControl(control: DukeFormControlDrawing): DukeDrawingInput {
  return {
    altText: control.altText,
    ...(control.anchor ? { anchor: control.anchor } : { transform: control.transform! }),
    formControl: {
      kind: dukeFormControlKindToInput(control.formControl.kind),
      macroName: control.formControl.macroName,
      rawClientData: control.formControl.rawClientData,
      rawObj: control.formControl.rawObj,
      rawProperties: control.formControl.rawProperties
    },
    hidden: control.hidden,
    kind: "formControl",
    locked: control.locked,
    name: control.name,
    printable: control.printable,
    title: control.title
  };
}

type DukeFormControlDrawingInput = Extract<DukeDrawingInput, { kind: "formControl" }> & {
  anchor: DukeDrawingAnchor;
};

function xlsxFormControlInputToDukeDrawing(input: XlsxFormControlInput): DukeFormControlDrawingInput {
  return {
    altText: input.altText,
    anchor: xlsxAnchorToDukeDrawingAnchor(input.anchor, input.editAs),
    formControl: {
      kind: xlsxFormControlKindToDukeKind(input.kind),
      macroName: input.macroName,
      rawClientData: input.rawClientData ?? [],
      rawObj: input.kind.kind === "editbox" || input.kind.kind === "unknown" ? input.kind.rawObj : undefined,
      rawProperties: input.kind.kind === "editbox" || input.kind.kind === "unknown" ? input.kind.rawProperties ?? [] : []
    },
    hidden: input.hidden,
    kind: "formControl",
    locked: input.locked,
    name: input.name,
    printable: input.printable,
    title: input.title
  };
}

function reconcileCheckedOptionButtons(worksheet: ReturnType<Workbook["getSheet"]>) {
  const checkedPaths = worksheet.formControls.flatMap((control) => (
    control.formControl.kind.kind === "optionButton" && control.formControl.kind.state === "checked"
      ? [control.drawingPath]
      : []
  ));
  for (const path of checkedPaths) {
    const current = worksheet.formControls.find((control) => (
      control.drawingPath.length === path.length
      && control.drawingPath.every((segment, index) => segment === path[index])
    ));
    if (current?.formControl.kind.kind === "optionButton" && current.formControl.kind.state === "checked") {
      worksheet.setFormControlCheckState(current.drawingPath, "checked");
    }
  }
}

function formControlLinkTouchesPivot(
  workbook: Workbook,
  pivots: readonly XlsxPivotTable[],
  sourceSheetIndex: number,
  kind: DukeFormControlKind | ReturnType<typeof xlsxFormControlKindToDukeKind>
) {
  if (!pivots.length || !("cellLink" in kind) || !kind.cellLink) return false;
  const names = workbook.namedRanges as Array<{ name: string; sheetIndex?: number | null; refersTo: string }>;
  const sheetNames = workbook.sheetNames;
  const resolve = (reference: string, sheetIndex: number, depth: number): boolean => {
    if (depth === 0) return false;
    let address = reference.trim().replace(/^=\s*/, "");
    const separator = address.lastIndexOf("!");
    if (separator >= 0) {
      const rawSheet = address.slice(0, separator).trim();
      const sheetName = rawSheet.startsWith("'") && rawSheet.endsWith("'")
        ? rawSheet.slice(1, -1).replace(/''/g, "'") : rawSheet;
      sheetIndex = sheetNames.findIndex(name => name.toLowerCase() === sheetName.toLowerCase());
      if (sheetIndex < 0) return false;
      address = address.slice(separator + 1);
    }
    const parsed = parseXlsxRange(address);
    if (parsed?.kind === "cells" && !parsed.sheetName
      && parsed.range.start.row === parsed.range.end.row && parsed.range.start.col === parsed.range.end.col) {
      return Boolean(findIntersectingPivot(pivots, sheetNames[sheetIndex], parsed.range));
    }
    const matching = names.filter(name => name.name.toLowerCase() === address.toLowerCase());
    const named = matching.find(name => name.sheetIndex === sheetIndex) ?? matching.find(name => name.sheetIndex == null);
    return named ? resolve(named.refersTo, sheetIndex, depth - 1) : false;
  };
  return resolve(kind.cellLink, sourceSheetIndex, 4);
}

function formControlInteractionChanged(
  current: DukeFormControlKind,
  next: DukeFormControlKind | ReturnType<typeof xlsxFormControlKindToDukeKind>
) {
  if (current.kind !== next.kind) {
    return true;
  }
  if ("cellLink" in current && "cellLink" in next && current.cellLink !== next.cellLink) {
    return true;
  }
  switch (current.kind) {
    case "checkbox":
    case "optionButton":
      return next.kind === current.kind && current.state !== next.state;
    case "dropdown":
      return next.kind === "dropdown" && current.selected !== next.selected;
    case "listBox":
      return next.kind === "listBox" && (
        current.selection !== next.selection
        || current.selected.length !== (next.selected?.length ?? 0)
        || current.selected.some((value, index) => value !== next.selected?.[index])
      );
    case "scrollbar":
    case "spinner":
      return next.kind === current.kind && current.value !== next.value;
    default:
      return false;
  }
}

function parseWorksheetFreezePanes(worksheet: ReturnType<Workbook["getSheet"]>): XlsxFreezePanes | null {
  const rawFreezePanes = worksheet.freezePanes as Record<string, unknown> | null | undefined;
  const row = typeof rawFreezePanes?.row === "number" && rawFreezePanes.row >= 0 ? rawFreezePanes.row : null;
  const col = typeof rawFreezePanes?.col === "number" && rawFreezePanes.col >= 0 ? rawFreezePanes.col : null;
  if (row === null && col === null) {
    return null;
  }

  return {
    col: col ?? 0,
    row: row ?? 0
  };
}

function parseWorksheetDataValidations(worksheet: ReturnType<Workbook["getSheet"]>): XlsxDataValidation[] {
  const rawDataValidations = Array.isArray(worksheet.dataValidations) ? worksheet.dataValidations : [];

  return rawDataValidations.flatMap((entry) => {
    if (!entry || typeof entry !== "object") {
      return [];
    }

    const validation = entry as Record<string, unknown>;
    const ranges = Array.isArray(validation.ranges)
      ? validation.ranges.flatMap((range) => {
          if (typeof range !== "string") {
            return [];
          }

          const parsedRange = parseA1RangeReference(range);
          return parsedRange ? [parsedRange] : [];
        })
      : [];
    const validationType = typeof validation.validationType === "string" ? validation.validationType : null;
    if (!validationType || ranges.length === 0) {
      return [];
    }

    return [{
      allowBlank: typeof validation.allowBlank === "boolean" ? validation.allowBlank : undefined,
      errorMessage: typeof validation.errorMessage === "string" ? validation.errorMessage : undefined,
      errorStyle: typeof validation.errorStyle === "string" ? validation.errorStyle : undefined,
      inputMessage: typeof validation.inputMessage === "string" ? validation.inputMessage : undefined,
      listSource: typeof validation.listSource === "string" ? validation.listSource : undefined,
      ranges,
      showDropdown: typeof validation.showDropdown === "boolean" ? validation.showDropdown : undefined,
      showErrorAlert: typeof validation.showErrorAlert === "boolean" ? validation.showErrorAlert : undefined,
      showInputMessage: typeof validation.showInputMessage === "boolean" ? validation.showInputMessage : undefined,
      validationType
    } satisfies XlsxDataValidation];
  });
}

function normalizeRange(range: XlsxCellRange): XlsxCellRange {
  return {
    start: {
      row: Math.min(range.start.row, range.end.row),
      col: Math.min(range.start.col, range.end.col)
    },
    end: {
      row: Math.max(range.start.row, range.end.row),
      col: Math.max(range.start.col, range.end.col)
    }
  };
}

function rangeToA1(range: XlsxCellRange): string {
  const normalized = normalizeRange(range);
  const start = cellAddressToA1(normalized.start);
  const end = cellAddressToA1(normalized.end);
  return start === end ? start : `${start}:${end}`;
}

function rangeContainsCell(range: XlsxCellRange, cell: XlsxCellAddress): boolean {
  const normalized = normalizeRange(range);
  return (
    cell.row >= normalized.start.row &&
    cell.row <= normalized.end.row &&
    cell.col >= normalized.start.col &&
    cell.col <= normalized.end.col
  );
}

function rangesIntersect(a: XlsxCellRange, b: XlsxCellRange): boolean {
  return a.start.row <= b.end.row && a.end.row >= b.start.row
    && a.start.col <= b.end.col && a.end.col >= b.start.col;
}

function mapWorksheetTables(
  worksheet: ReturnType<Workbook["getSheet"]> | null,
  autoFilterRanges: XlsxCellRange[] = []
): XlsxTable[] {
  const rawTables = (worksheet?.tables ?? []) as Array<Record<string, unknown>>;
  const mappedTables = rawTables.flatMap((table, index) => {
    const rawColumns = Array.isArray(table.columns) ? table.columns : [];
    const rawName = typeof table.name === "string" ? table.name : `Table${index + 1}`;
    const rawDisplayName =
      typeof table.displayName === "string"
        ? table.displayName
        : typeof table.name === "string"
          ? table.name
          : `Table ${index + 1}`;
    const rawReference = typeof table.reference === "string" ? table.reference : "";
    const reference = rawReference;
    const parsedRange = parseA1RangeReference(reference);
    if (!parsedRange) {
      return [];
    }

    return [{
      columns: rawColumns.map((column, columnIndex) => ({
        id: typeof (column as { id?: unknown }).id === "number" ? ((column as { id?: number }).id ?? columnIndex + 1) : columnIndex + 1,
        index: columnIndex,
        name: typeof (column as { name?: unknown }).name === "string" ? ((column as { name?: string }).name ?? `Column ${columnIndex + 1}`) : `Column ${columnIndex + 1}`
      })),
      displayName: rawDisplayName,
      end: parsedRange.end,
      headerRowCount: resolveWorkbookTableCount(table.headerRowCount, 1),
      headerRowCellStyle: typeof table.headerRowCellStyle === "string" ? table.headerRowCellStyle : undefined,
      name: rawName,
      reference,
      start: parsedRange.start,
      styleInfo: table.styleInfo as XlsxTable["styleInfo"] | undefined,
      totalsRowCount: resolveWorkbookTableCount(table.totalsRowCount, 0),
      totalsRowShown: resolveWorkbookTableBoolean(table.totalsRowShown)
    }];
  });

  const existingReferences = new Set(mappedTables.map((table) => table.reference));
  const mappedAutoFilterTables = autoFilterRanges.flatMap((range, index) => {
    const reference = rangeToA1(range);
    if (existingReferences.has(reference)) {
      return [];
    }

    const columnCount = Math.max(0, range.end.col - range.start.col + 1);
    const columns = Array.from({ length: columnCount }, (_, columnIndex) => {
      const headerValue = worksheet
        ? decodeHtmlEntities(worksheet.getFormattedValueAt(range.start.row, range.start.col + columnIndex) ?? "")
        : "";
      return {
        id: columnIndex + 1,
        index: columnIndex,
        name: headerValue.trim().length > 0 ? headerValue : `Column ${columnIndex + 1}`
      };
    });

    return [{
      columns,
      displayName: `AutoFilter ${index + 1}`,
      end: range.end,
      headerRowCount: 1,
      name: `__autofilter_${index + 1}_${reference}`,
      reference,
      start: range.start,
      totalsRowCount: 0,
      totalsRowShown: false
    } satisfies XlsxTable];
  });

  return [...mappedTables, ...mappedAutoFilterTables];
}

function resolveWorkbookTableCount(value: unknown, fallback: number) {
  if (typeof value === "number" && Number.isFinite(value) && value >= 0) {
    return value;
  }

  if (typeof value === "string") {
    const parsed = Number.parseInt(value, 10);
    if (Number.isFinite(parsed) && parsed >= 0) {
      return parsed;
    }
  }

  return fallback;
}

function resolveWorkbookTableBoolean(value: unknown) {
  if (typeof value === "boolean") {
    return value;
  }

  if (typeof value === "number") {
    return value !== 0;
  }

  if (typeof value === "string") {
    const normalized = value.trim().toLowerCase();
    if (normalized === "0" || normalized === "false" || normalized === "") {
      return false;
    }
    if (normalized === "1" || normalized === "true") {
      return true;
    }
  }

  return false;
}

function fileStem(fileName: string): string {
  const normalized = fileName.trim();
  const lastDot = normalized.lastIndexOf(".");
  return lastDot > 0 ? normalized.slice(0, lastDot) : normalized;
}

function pxToSheetRowHeight(heightPx: number): number {
  return Math.max(heightPx, MIN_ROW_HEIGHT_PX) / 1.33;
}

function cssColor(color: Record<string, unknown> | undefined): string | null {
  if (!color?.hex) {
    return null;
  }

  const hex = String(color.hex);
  const rgb = hex.length === 8 ? hex.slice(2) : hex;
  return `#${rgb}`;
}

function mapBorder(edge: { style: string; color?: { hex?: string } }): string {
  const color = cssColor(edge.color as Record<string, unknown> | undefined) ?? "#000000";
  const widthMap: Record<string, string> = {
    dashed: "1px",
    dotted: "1px",
    double: "3px",
    hair: "1px",
    medium: "2px",
    thick: "3px",
    thin: "1px"
  };
  const styleMap: Record<string, string> = {
    dashDot: "dashed",
    dashDotDot: "dotted",
    dashed: "dashed",
    dotted: "dotted",
    double: "double",
    hair: "solid",
    medium: "solid",
    mediumDashDot: "dashed",
    mediumDashDotDot: "dotted",
    mediumDashed: "dashed",
    slantDashDot: "dashed",
    thick: "solid",
    thin: "solid"
  };

  return `${widthMap[edge.style] ?? "1px"} ${styleMap[edge.style] ?? "solid"} ${color}`;
}

function decodeHtmlEntities(value: string): string {
  return value
    .replace(/&quot;/g, "\"")
    .replace(/&#34;/g, "\"")
    .replace(/&apos;/g, "'")
    .replace(/&#39;/g, "'")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&amp;/g, "&");
}

function pushHistoryEntry(stack: HistoryStack, entry: HistoryEntry) {
  stack.push(entry);
  if (stack.length > HISTORY_LIMIT) {
    const oldest = stack.shift()!;
    if (oldest.kind === "snapshot" && oldest.checkpoint) stack.archived = undefined;
    else if (!oldest.changes) stack.archived = null;
    else if (stack.archived !== null) {
      stack.archived ??= new Map();
      for (const change of oldest.changes) {
        stack.archived.set([change.sheetIndex, change.row, change.col, change.kind].join(":"), change);
      }
    }
  }
}

function normalizeCellValue(value: unknown) {
  return value ?? "";
}

function cloneCellStyle(style: unknown): unknown {
  if (!style || typeof style !== "object") {
    return style;
  }

  if (typeof structuredClone === "function") {
    try {
      return structuredClone(style);
    } catch {
      // Fall through to the JSON clone below.
    }
  }

  try {
    return JSON.parse(JSON.stringify(style));
  } catch {
    return style;
  }
}

function applyCellMutationState(
  worksheet: ReturnType<Workbook["getSheet"]>,
  cell: XlsxCellAddress,
  state: CellMutationState
) {
  if (state.formula) {
    worksheet.setFormula(cellAddressToA1(cell), state.formula);
  } else if (state.valueSnapshot) {
    worksheet.restoreValueSnapshotAt(cell.row, cell.col, state.valueSnapshot);
  } else {
    worksheet.setCell(cellAddressToA1(cell), normalizeCellValue(state.value));
  }

  if (state.style && typeof state.style === "object") {
    worksheet.setCellStyleAt(cell.row, cell.col, state.style);
  } else {
    if (worksheet.getCellStyleAt(cell.row, cell.col)?.fill?.fillType === "solid") {
      worksheet.setCellStyleAt(cell.row, cell.col, { fill: { fillType: "none" } });
    }
    setNumberFormatAt(worksheet, cell.row, cell.col, null);
  }
}

function escapeHtml(value: string) {
  return value
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function createAbortError() {
  if (typeof DOMException !== "undefined") {
    return new DOMException("Aborted", "AbortError");
  }

  const error = new Error("Aborted");
  error.name = "AbortError";
  return error;
}

function isAbortError(error: unknown) {
  return error instanceof Error && error.name === "AbortError";
}

async function resolveWorkbookBuffer(
  { file, src }: UseXlsxViewerControllerOptions,
  signal?: AbortSignal
): Promise<ArrayBuffer> {
  let buffer: ArrayBuffer;

  if (signal?.aborted) {
    throw createAbortError();
  }

  if (file) {
    buffer = file;
  } else if (src) {
    let response: Response;
    try {
      response = await fetch(src, { signal });
    } catch (error) {
      if (isAbortError(error)) {
        throw error;
      }

      throw new Error(
        "Failed to fetch workbook. The remote URL may be blocked by CORS, unavailable, or not directly downloadable from the browser."
      );
    }
    if (!response.ok) {
      throw new Error(`Failed to fetch workbook (status ${response.status})`);
    }
    buffer = await response.arrayBuffer();
  } else {
    throw new Error("Either `file` or `src` must be provided.");
  }

  return buffer;
}

function downloadArrayBuffer(file: ArrayBuffer, fileName: string) {
  const blob = new Blob([file], { type: XLSX_MIME_TYPE });
  const objectUrl = URL.createObjectURL(blob);
  const anchor = document.createElement("a");
  anchor.href = objectUrl;
  anchor.download = fileName;
  document.body.append(anchor);
  anchor.click();
  anchor.remove();
  setTimeout(() => URL.revokeObjectURL(objectUrl), 0);
}

function downloadBytes(bytes: Uint8Array, fileName: string, mimeType: string) {
  const normalizedBytes = new Uint8Array(bytes.byteLength);
  normalizedBytes.set(bytes);
  const blob = new Blob([normalizedBytes], { type: mimeType });
  const objectUrl = URL.createObjectURL(blob);
  const anchor = document.createElement("a");
  anchor.href = objectUrl;
  anchor.download = fileName;
  document.body.append(anchor);
  anchor.click();
  anchor.remove();
  setTimeout(() => URL.revokeObjectURL(objectUrl), 0);
}

function downloadText(text: string, fileName: string, mimeType: string) {
  const blob = new Blob([text], { type: mimeType });
  const objectUrl = URL.createObjectURL(blob);
  const anchor = document.createElement("a");
  anchor.href = objectUrl;
  anchor.download = fileName;
  document.body.append(anchor);
  anchor.click();
  anchor.remove();
  setTimeout(() => URL.revokeObjectURL(objectUrl), 0);
}

function downloadUrl(src: string, fileName: string) {
  const anchor = document.createElement("a");
  anchor.href = src;
  anchor.download = fileName;
  anchor.rel = "noreferrer";
  document.body.append(anchor);
  anchor.click();
  anchor.remove();
}

export function useXlsxViewerController(options: UseXlsxViewerControllerOptions): XlsxViewerController {
  const {
    allowFreezeInReadOnly = false,
    allowHideInReadOnly = false,
    allowResizeInReadOnly = false,
    copyVisibleCellsOnly = false,
    deferLoadingAboveBytes = DEFAULT_DEFER_LOADING_ABOVE_BYTES,
    file,
    fileName,
    formatCopiedCell,
    formatDisplayedCell,
    locale = "en-US",
    messages: messageOverrides,
    maxFileSizeBytes = DEFAULT_MAX_FILE_SIZE_BYTES,
    readOnly: requestedReadOnly = false,
    readOnlyAboveBytes = 0,
    showHiddenSheets = false,
    skipXmlParsing = false,
    src,
    useWorker = true
  } = options;
  const messages = React.useMemo(() => resolveMessages(locale, messageOverrides), [locale, messageOverrides]);
  // Read when copying, so that an inline formatter does not rebuild the controller on every render.
  const formatCopiedCellRef = React.useRef(formatCopiedCell);
  formatCopiedCellRef.current = formatCopiedCell;
  const [isLoading, setIsLoading] = React.useState(Boolean(file ?? src));
  const [error, setError] = React.useState<Error | null>(null);
  const [workbook, setWorkbook] = React.useState<Workbook | null>(null);
  const [readOnlyLayouts, setReadOnlyLayouts] = React.useState<Record<number, ReadOnlySheetLayout>>({});
  const [workbookSheets, setSheets] = React.useState<XlsxSheetData[]>([]);
  const [chartsByWorkbookSheetIndex, setChartsByWorkbookSheetIndex] = React.useState<XlsxChart[][]>([]);
  const [chartsheets, setChartsheets] = React.useState<XlsxChartsheet[]>([]);
  const [tabs, setTabs] = React.useState<XlsxWorkbookTab[]>([]);
  const [isChartsLoading, setIsChartsLoading] = React.useState(false);
  const [workerTablesByWorkbookSheetIndex, setWorkerTablesByWorkbookSheetIndex] = React.useState<XlsxTable[][]>([]);
  const [pivotTables, setPivotTables] = React.useState<XlsxPivotTable[]>([]);
  const [pivotFieldListVisible, setPivotFieldListVisibleState] = React.useState(false);
  const pivotFieldListRequestedRef = React.useRef(true);
  const setPivotFieldListVisible = React.useCallback((visible: boolean) => {
    pivotFieldListRequestedRef.current = visible;
    setPivotFieldListVisibleState(visible);
  }, []);
  const [formControlsByWorkbookSheetIndex, setFormControlsByWorkbookSheetIndex] = React.useState<XlsxFormControl[][]>([]);
  const [imagesByWorkbookSheetIndex, setImagesByWorkbookSheetIndex] = React.useState<XlsxImage[][]>([]);
  const [shapesByWorkbookSheetIndex, setShapesByWorkbookSheetIndex] = React.useState<XlsxShape[][]>([]);
  const [activeSheetIndex, setActiveSheetIndexState] = React.useState(0);
  const [activeTabIndex, setActiveTabIndexState] = React.useState(0);
  const [zoomScaleOverridesByTabId, setZoomScaleOverridesByTabId] = React.useState<Record<string, number>>({});
  const [activeCell, setActiveCell] = React.useState<XlsxCellAddress | null>(null);
  const [selectionRanges, setSelectionRanges] = React.useState<XlsxCellRange[]>([]);
  const selection = selectionRanges.at(-1) ?? null;
  const setSelection = React.useCallback((range: XlsxCellRange | null) => {
    setSelectionRanges(range ? [range] : []);
  }, []);
  const [highlightedRanges, setHighlightedRanges] = React.useState<XlsxRangeHighlight[]>([]);
  const [selectedChartId, setSelectedChartId] = React.useState<string | null>(null);
  const [selectedChartElement, setSelectedChartElement] = React.useState<XlsxChartElementSelection | null>(null);
  const [selectedImageId, setSelectedImageId] = React.useState<string | null>(null);
  const workbookIdentity = React.useMemo(() => ({}), [file, src]);
  const packageBase = React.useRef<Uint8Array | undefined>(undefined);
  const [{ revision, valueEdit }, advanceRevision] = React.useReducer(
    (current: { revision: number; valueEdit: ValueEdit | null }, edit: ValueEdit | null | "reset") =>
      edit === "reset" ? { revision: 0, valueEdit: null } : { revision: current.revision + 1, valueEdit: edit },
    { revision: 0, valueEdit: null }
  );
  const revisionListeners = React.useRef(new Set<() => void>());
  const subscribeToRevision = React.useCallback((listener: () => void) => {
    const listeners = revisionListeners.current;
    listeners.add(listener);
    return () => { listeners.delete(listener); };
  }, []);
  React.useEffect(() => {
    for (const listener of revisionListeners.current) listener();
  }, [revision, workbook]);
  const selectionAnchorRef = React.useRef<XlsxCellAddress | null>(null);
  const undoStackRef = React.useRef<HistoryStack>([]);
  const redoStackRef = React.useRef<HistoryStack>([]);
  const isApplyingHistoryRef = React.useRef(false);
  const [historyRevision, setHistoryRevision] = React.useState(0);
  const [shouldAutoCalculate, setShouldAutoCalculate] = React.useState(false);
  const [workerCellSnapshotRevision, setWorkerCellSnapshotRevision] = React.useState(0);
  const [isWorkerBacked, setIsWorkerBacked] = React.useState(false);
  const [sortState, setSortState] = React.useState<XlsxTableSortState | null>(null);
  const [forcedReadOnly, setForcedReadOnly] = React.useState(false);
  const releaseXmlRecordsRef = React.useRef<(() => void) | null>(null);
  const loadGenerationRef = React.useRef(0);
  const deferredBufferRef = React.useRef<ArrayBuffer | null>(null);
  const [deferredLoadFileSize, setDeferredLoadFileSize] = React.useState<number | null>(null);
  const retainedObjectUrlsRef = React.useRef(new Set<string>());
  const imageAssetsRef = React.useRef<WorkbookImageAssets | null>(null);
  const chartAssetsRef = React.useRef<WorkbookChartAssets | null>(null);
  const chartLoadRequestTokenRef = React.useRef(0);
  const chartDisplayFallbackCleanupRef = React.useRef<(() => void) | null>(null);
  const sheetOriginsRef = React.useRef<Array<WorkbookImageSheetOrigin | null>>([]);
  const workerClientRef = React.useRef<XlsxWorkerClient | null>(null);
  const workerCellSnapshotCacheRef = React.useRef(new Map<string, WorkerCellSnapshot>());
  const displayFileName = React.useMemo(() => resolveDisplayFileName(src, fileName), [fileName, src]);
  const shouldDeferLoading = deferLoadingAboveBytes > 0;
  const readOnly = requestedReadOnly || forcedReadOnly;
  const sheets = React.useMemo(() => readOnly
    ? workbookSheets.map(sheet => applyReadOnlyLayout(sheet, readOnlyLayouts[sheet.workbookSheetIndex]))
    : workbookSheets, [readOnly, readOnlyLayouts, workbookSheets]);
  const drawingMutationEpoch = React.useRef(0);
  const drawingMutationState = React.useRef({ workbook, revision, readOnly, activeCell, activeSheetIndex });
  drawingMutationState.current = { workbook, revision, readOnly, activeCell, activeSheetIndex };
  const canResize = !readOnly || (requestedReadOnly && allowResizeInReadOnly && !forcedReadOnly);
  const shouldForceReadOnlyForBuffer = React.useCallback((bufferByteLength: number) => (
    !requestedReadOnly && readOnlyAboveBytes > 0 && bufferByteLength > readOnlyAboveBytes
  ), [readOnlyAboveBytes, requestedReadOnly]);
  const disposeWorkerClient = React.useCallback(() => {
    workerClientRef.current?.dispose();
    workerClientRef.current = null;
  }, []);

  const getWorkerClient = React.useCallback(() => {
    if (!workerClientRef.current) {
      workerClientRef.current = new XlsxWorkerClient(useWorker);
    }

    return workerClientRef.current;
  }, [useWorker]);

  const clearImageAssets = React.useCallback(() => {
    releaseXmlRecordsRef.current?.();
    releaseXmlRecordsRef.current = null;
    for (const url of retainedObjectUrlsRef.current) URL.revokeObjectURL(url);
    retainedObjectUrlsRef.current.clear();
    revokeWorkbookImageAssets(imageAssetsRef.current);
    imageAssetsRef.current = null;
    sheetOriginsRef.current = [];
    setFormControlsByWorkbookSheetIndex([]);
    setImagesByWorkbookSheetIndex([]);
    setShapesByWorkbookSheetIndex([]);
  }, []);

  const clearChartAssets = React.useCallback(() => {
    chartLoadRequestTokenRef.current += 1;
    chartDisplayFallbackCleanupRef.current?.();
    chartDisplayFallbackCleanupRef.current = null;
    chartAssetsRef.current = null;
    setChartsByWorkbookSheetIndex([]);
    setChartsheets([]);
    setTabs([]);
    setIsChartsLoading(false);
  }, []);

  const setImageAssets = React.useCallback((assets: WorkbookImageAssets | null) => {
    for (const url of imageAssetsRef.current?.objectUrls ?? []) retainedObjectUrlsRef.current.add(url);
    imageAssetsRef.current = assets;
    sheetOriginsRef.current = assets?.sheetOrigins.slice() ?? [];
    setFormControlsByWorkbookSheetIndex(assets?.formControlsByWorkbookSheetIndex ?? []);
    setImagesByWorkbookSheetIndex(assets?.imagesByWorkbookSheetIndex ?? []);
    setShapesByWorkbookSheetIndex(assets?.shapesByWorkbookSheetIndex ?? []);
  }, []);

  const setChartAssets = React.useCallback((assets: WorkbookChartAssets | null) => {
    const previous = chartAssetsRef.current;
    if (assets && previous && assets !== previous) {
      const byPath = new Map(previous.chartsByWorkbookSheetIndex.flat().filter(chart => chart.chartPath).map(chart => [chart.chartPath!, chart]));
      const used = new Set([...byPath.values()].map(chart => chart.id));
      const origins = new Map<string, import("./charts").WorkbookChartOrigin>();
      assets.chartsByWorkbookSheetIndex = assets.chartsByWorkbookSheetIndex.map(charts => charts.map(chart => {
        const prior = chart.chartPath ? byPath.get(chart.chartPath) : undefined;
        const oldId = chart.id;
        const id = prior?.id ?? (used.has(oldId) ? `chart-${crypto.randomUUID()}` : oldId);
        used.add(id);
        const origin = assets.chartOriginsById.get(oldId);
        if (origin) origins.set(id, origin);
        if (oldId === id) return chart;
        const series = chart.series.map((entry, index) => ({ ...entry, id: `${id}-series-${index}` }));
        let ordinal = 0;
        return { ...chart, id, series, typeGroups: chart.typeGroups?.map(group => ({ ...group, series: group.series.map(() => series[ordinal++]) })) };
      }));
      assets.chartOriginsById = origins;
      for (const sheet of assets.chartsheets) sheet.chartIds = assets.chartsByWorkbookSheetIndex[sheet.workbookSheetIndex ?? -1]?.map(chart => chart.id) ?? sheet.chartIds;
    }
    chartAssetsRef.current = assets;
    setChartsByWorkbookSheetIndex(assets?.chartsByWorkbookSheetIndex ?? []);
    setChartsheets(assets?.chartsheets ?? []);
    setTabs(assets?.tabs ?? []);
    setIsChartsLoading(false);
  }, []);

  const ensureChartAssetsHydrated = React.useCallback((
    targetWorkbook: Workbook | null,
    targetSheets: XlsxSheetData[]
  ) => {
    const currentAssets = chartAssetsRef.current;
    if (
      currentAssets
      && (
        currentAssets.chartOriginsById.size > 0
        || !targetWorkbook
        || !imageAssetsRef.current
      )
    ) {
      return currentAssets;
    }

    if (!targetWorkbook || !imageAssetsRef.current) {
      return chartAssetsRef.current;
    }

    const assets = loadWorkbookChartAssets(
      targetWorkbook,
      imageAssetsRef.current,
      buildVisibleSheetIndexMap(targetSheets),
      showHiddenSheets
    );
    chartAssetsRef.current = assets;
    return assets;
  }, [showHiddenSheets]);

  const loadPreparedWorkbook = React.useCallback(async (buffer: ArrayBuffer, isCurrent: () => boolean = () => true) => {
    const defaultFonts = loadSpreadsheetFonts(["Calibri", "Arial"]);
    const forced = shouldForceReadOnlyForBuffer(buffer.byteLength);
    const editable = !requestedReadOnly && !forced;
    const snapshot = await getWorkerClient().loadWorkbook(buffer, skipXmlParsing, showHiddenSheets, editable || !useWorker);
    if (!isCurrent()) return;
    await Promise.all([defaultFonts, loadSpreadsheetFonts(snapshot.fontFamilies)]);
    if (!isCurrent()) return;
    const nextWorkbook = snapshot.workbookSnapshot
      ? (await getSheetsWasmModule()).Workbook.fromSnapshot(snapshot.workbookSnapshot)
      : null;
    if (!isCurrent()) { nextWorkbook?.free(); return; }
    releaseXmlRecordsRef.current?.();
    releaseXmlRecordsRef.current = restoreWorkbookXmlRecords(snapshot.xmlRecords);
    setForcedReadOnly(forced);
    setImageAssets(snapshot.imageAssets);
    setWorkbook(nextWorkbook);
    setSheets(snapshot.sheets);
    setChartAssets({ chartsByWorkbookSheetIndex: snapshot.chartsByWorkbookSheetIndex, chartsheets: snapshot.chartsheets, tabs: snapshot.tabs, chartOriginsById: snapshot.chartOriginsById });
    setFormControlsByWorkbookSheetIndex(snapshot.formControlsByWorkbookSheetIndex);
    setWorkerTablesByWorkbookSheetIndex(snapshot.tablesByWorkbookSheetIndex);
    setPivotTables(snapshot.pivotTables);
    setShouldAutoCalculate(editable && snapshot.shouldAutoCalculate);
    setIsWorkerBacked(!nextWorkbook);
    setSortState(null);
    setIsLoading(false);
  }, [getWorkerClient, requestedReadOnly, setChartAssets, setImageAssets, shouldForceReadOnlyForBuffer, showHiddenSheets, skipXmlParsing, useWorker]);

  const refreshCharts = React.useCallback((
    target: Workbook,
    targetSheets: XlsxSheetData[],
    reusable?: ReadonlyMap<string, XlsxChart>
  ) => {
    if (reusable && chartAssetsRef.current?.chartsByWorkbookSheetIndex.every(list =>
      list.every(chart => chart.chartPath && reusable.get(chart.chartPath) === chart))) return;
    setChartAssets(loadWorkbookChartAssets(
      target, imageAssetsRef.current, buildVisibleSheetIndexMap(targetSheets), showHiddenSheets, reusable
    ));
  }, [setChartAssets, showHiddenSheets]);

  const refreshWorkbookState = React.useCallback((targetWorkbook: Workbook, reusable?: ReadonlyMap<string, XlsxChart>) => {
    setPivotTables(readPivotTables(targetWorkbook));
    const currentFormControls = imageAssetsRef.current?.formControlsByWorkbookSheetIndex ?? [];
    const nextFormControls = refreshWorkbookFormControls(
      targetWorkbook,
      currentFormControls,
      imageAssetsRef.current?.themePalette
    );
    if (imageAssetsRef.current) {
      imageAssetsRef.current.formControlsByWorkbookSheetIndex = nextFormControls;
    }
    setFormControlsByWorkbookSheetIndex(nextFormControls);
    const nextSheets = buildSheetList(
      targetWorkbook,
      imageAssetsRef.current?.sheetStatesByWorkbookSheetIndex,
      imageAssetsRef.current?.themePalette,
      imageAssetsRef.current?.styleById,
      imageAssetsRef.current?.namedCellStyleByName,
      imageAssetsRef.current?.tableStyleByName,
      showHiddenSheets
    );
    setSheets(nextSheets);
    refreshCharts(targetWorkbook, nextSheets, reusable);
    advanceRevision(null);
  }, [refreshCharts, showHiddenSheets]);

  const refreshCellValue = React.useCallback((
    target: Workbook,
    sheet: XlsxSheetData | null | undefined,
    cell: XlsxCellAddress,
    before: CellMutationState,
    after: CellMutationState
  ) => {
    const images = imageAssetsRef.current;
    const charts = chartAssetsRef.current;
    if (!sheet || !images || !charts || before.formula || after.formula || workbookHasFormulas(target)) {
      refreshWorkbookState(target);
      return;
    }

    const reusable = reusableChartsAfterValueEdit(charts, images, sheet, cell);
    if (!preservesSheetBounds(sheet, cell, before.value, after.value) || pivotTables.length
      || images.formControlsByWorkbookSheetIndex.some(controls => controls.length)) {
      refreshWorkbookState(target, reusable);
      return;
    }

    refreshCharts(target, sheets, reusable);
    advanceRevision({ ...cell, workbookSheetIndex: sheet.workbookSheetIndex });
  }, [pivotTables.length, refreshCharts, refreshWorkbookState, sheets]);

  React.useEffect(() => () => {
    releaseXmlRecordsRef.current?.();
    releaseXmlRecordsRef.current = null;
    chartDisplayFallbackCleanupRef.current?.();
    chartDisplayFallbackCleanupRef.current = null;
    for (const url of retainedObjectUrlsRef.current) URL.revokeObjectURL(url);
    retainedObjectUrlsRef.current.clear();
    revokeWorkbookImageAssets(imageAssetsRef.current);
    disposeWorkerClient();
  }, [disposeWorkerClient]);

  React.useEffect(() => {
    loadGenerationRef.current += 1;
    packageBase.current = undefined;
    setReadOnlyLayouts({});
    if (!file && !src) {
      disposeWorkerClient();
      setForcedReadOnly(false);
      setWorkbook(null);
      setPivotTables([]);
      setSheets([]);
      clearChartAssets();
      setWorkerTablesByWorkbookSheetIndex([]);
      clearImageAssets();
      setError(null);
      setIsLoading(false);
      setIsWorkerBacked(false);
      deferredBufferRef.current = null;
      setDeferredLoadFileSize(null);
      setActiveSheetIndexState(0);
      setActiveTabIndexState(0);
      setActiveCell(null);
      setSelection(null);
      setHighlightedRanges([]);
      setSelectedChartId(null);
      setSelectedChartElement(null);
      setSelectedImageId(null);
      selectionAnchorRef.current = null;
      undoStackRef.current = [];
      redoStackRef.current = [];
      setHistoryRevision(0);
      setShouldAutoCalculate(false);
      workerCellSnapshotCacheRef.current.clear();
      setWorkerCellSnapshotRevision(0);
      setSortState(null);
      setZoomScaleOverridesByTabId({});
      advanceRevision("reset");
      return;
    }

    let isCurrent = true;
    const abortController = new AbortController();
    setIsLoading(true);
    setError(null);
    clearImageAssets();
    clearChartAssets();
    setWorkerTablesByWorkbookSheetIndex([]);
    setIsWorkerBacked(false);
    deferredBufferRef.current = null;
    setDeferredLoadFileSize(null);
    setActiveSheetIndexState(0);
    setActiveTabIndexState(0);
    setActiveCell(null);
    setSelection(null);
    setHighlightedRanges([]);
    setSelectedChartId(null);
    setSelectedChartElement(null);
    setSelectedImageId(null);
    selectionAnchorRef.current = null;
    undoStackRef.current = [];
    redoStackRef.current = [];
    setHistoryRevision(0);
    setShouldAutoCalculate(false);
    workerCellSnapshotCacheRef.current.clear();
    setWorkerCellSnapshotRevision(0);
    setSortState(null);
    setZoomScaleOverridesByTabId({});
    advanceRevision("reset");
    disposeWorkerClient();

    void resolveWorkbookBuffer({ file, src }, abortController.signal)
      .then(async (buffer) => {
        if (!isCurrent || abortController.signal.aborted) {
          return;
        }

        if (maxFileSizeBytes > 0 && buffer.byteLength > maxFileSizeBytes) {
          throw new XlsxFileSizeLimitExceededError(buffer.byteLength, maxFileSizeBytes);
        }

        if (shouldDeferLoading && buffer.byteLength > deferLoadingAboveBytes) {
          deferredBufferRef.current = buffer;
          setDeferredLoadFileSize(buffer.byteLength);
          setWorkbook(null);
          setPivotTables([]);
          setSheets([]);
          clearChartAssets();
          setWorkerTablesByWorkbookSheetIndex([]);
          setIsLoading(false);
          return;
        }
        await loadPreparedWorkbook(buffer, () => isCurrent && !abortController.signal.aborted);
      })
      .catch((nextError: unknown) => {
        if (!isCurrent || isAbortError(nextError)) {
          return;
        }

        setWorkbook(null);
        setPivotTables([]);
        setSheets([]);
        clearChartAssets();
        setWorkerTablesByWorkbookSheetIndex([]);
        clearImageAssets();
        setShouldAutoCalculate(false);
        setIsWorkerBacked(false);
        setSortState(null);
        setError(nextError instanceof Error ? nextError : new Error("Could not load workbook."));
        setIsLoading(false);
      });

    return () => {
      isCurrent = false;
      loadGenerationRef.current += 1;
      abortController.abort();
      disposeWorkerClient();
    };
  }, [
    clearChartAssets,
    clearImageAssets,
    deferLoadingAboveBytes,
    disposeWorkerClient,
    file,
    getWorkerClient,
    loadPreparedWorkbook,
    maxFileSizeBytes,
    setImageAssets,
    shouldDeferLoading,
    shouldForceReadOnlyForBuffer,
    src,
    showHiddenSheets
  ]);

  const activeTab = tabs[activeTabIndex] ?? null;
  const activeSheet = activeTab?.kind === "sheet"
    ? sheets[activeTab.sheetIndex ?? -1] ?? null
    : null;
  const workerCell = React.useDeferredValue(isWorkerBacked ? activeCell : null);
  const workerSheet = React.useDeferredValue(isWorkerBacked ? activeSheet : null);
  const deferredMetadataCell = isWorkerBacked ? workerCell : activeCell;
  const deferredMetadataSheet = isWorkerBacked ? workerSheet : activeSheet;
  const activeZoomTabKey = activeTab?.id ?? DEFAULT_ZOOM_TAB_KEY;
  const defaultZoomScale = React.useMemo(
    () => resolveDefaultZoomScale(activeTab, activeSheet),
    [activeSheet, activeTab]
  );
  const zoomScale = React.useMemo(
    () => clampZoomScale(zoomScaleOverridesByTabId[activeZoomTabKey] ?? defaultZoomScale),
    [activeZoomTabKey, defaultZoomScale, zoomScaleOverridesByTabId]
  );
  const canZoomIn = zoomScale < MAX_ZOOM_SCALE;
  const canZoomOut = zoomScale > MIN_ZOOM_SCALE;

  React.useEffect(() => {
    setActiveCell(null);
    setSelection(null);
    setSelectedChartId(null);
    setSelectedChartElement(null);
    setSelectedImageId(null);
    selectionAnchorRef.current = null;
    setSortState(null);
  }, [activeTabIndex]);

  const setActiveSheetIndex = React.useCallback((index: number) => {
    setActiveSheetIndexState((currentIndex) => {
      if (index < 0 || index >= sheets.length) {
        return currentIndex;
      }
      const targetSheet = sheets[index];
      const tabIndex = tabs.findIndex((tab) => tab.kind === "sheet" && tab.workbookSheetIndex === targetSheet?.workbookSheetIndex);
      if (tabIndex >= 0) {
        setActiveTabIndexState(tabIndex);
      }
      return index;
    });
  }, [sheets, tabs]);

  const setActiveTabIndex = React.useCallback((index: number) => {
    setActiveTabIndexState((currentIndex) => {
      if (index < 0 || index >= tabs.length) {
        return currentIndex;
      }

      const targetTab = tabs[index];
      if (targetTab?.kind === "sheet" && typeof targetTab.sheetIndex === "number") {
        setActiveSheetIndexState(targetTab.sheetIndex);
      }
      return index;
    });
  }, [tabs]);

  const highlightRanges = React.useCallback((references: string | readonly string[], options: XlsxHighlightRangeOptions = {}) => {
    const inputs = typeof references === "string" ? [references] : references;
    if (!Array.isArray(inputs) || isLoading || error) {
      return false;
    }
    const nextHighlights: XlsxRangeHighlight[] = [];
    let firstSheetIndex = activeSheetIndex;
    for (const reference of inputs) {
      const parsed = parseXlsxRange(reference);
      if (!parsed) {
        return false;
      }
      const requestedSheetName = parsed.sheetName?.toLowerCase();
      const sheetIndex = requestedSheetName === undefined
        ? options.sheetIndex ?? activeSheetIndex
        : sheets.findIndex((sheet) => sheet.name.toLowerCase() === requestedSheetName);
      const sheet = Number.isInteger(sheetIndex) ? sheets[sheetIndex] : undefined;
      if (!sheet) {
        return false;
      }
      if (nextHighlights.length === 0) {
        firstSheetIndex = sheetIndex;
      }
      nextHighlights.push({
        ...parsed,
        autoScroll: nextHighlights.length === 0 && (options.autoScroll ?? true),
        sheetName: sheet.name,
        workbookSheetIndex: sheet.workbookSheetIndex
      });
    }
    setHighlightedRanges(nextHighlights);
    if (nextHighlights[0]?.autoScroll) {
      setActiveSheetIndex(firstSheetIndex);
    }
    return true;
  }, [activeSheetIndex, error, isLoading, setActiveSheetIndex, sheets]);

  const clearHighlightedRanges = React.useCallback(() => setHighlightedRanges([]), []);

  const setZoomScale = React.useCallback((nextZoomScale: number) => {
    const normalizedZoomScale = clampZoomScale(nextZoomScale);
    setZoomScaleOverridesByTabId((current) => {
      if (current[activeZoomTabKey] === normalizedZoomScale) {
        return current;
      }

      return {
        ...current,
        [activeZoomTabKey]: normalizedZoomScale
      };
    });
  }, [activeZoomTabKey]);

  const resetZoom = React.useCallback(() => {
    setZoomScaleOverridesByTabId((current) => {
      if (current[activeZoomTabKey] === undefined) {
        return current;
      }

      const next = { ...current };
      delete next[activeZoomTabKey];
      return next;
    });
  }, [activeZoomTabKey]);

  const zoomIn = React.useCallback(() => {
    setZoomScale(resolveNextZoomScale(zoomScale, 1));
  }, [setZoomScale, zoomScale]);

  const zoomOut = React.useCallback(() => {
    setZoomScale(resolveNextZoomScale(zoomScale, -1));
  }, [setZoomScale, zoomScale]);

  React.useEffect(() => {
    setActiveTabIndexState((current) => {
      if (tabs.length === 0) {
        return 0;
      }
      return Math.min(current, tabs.length - 1);
    });
  }, [tabs.length]);

  const continueDeferredLoad = React.useCallback(() => {
    const buffer = deferredBufferRef.current;
    if (!buffer) return;
    if (maxFileSizeBytes > 0 && buffer.byteLength > maxFileSizeBytes) {
      setError(new XlsxFileSizeLimitExceededError(buffer.byteLength, maxFileSizeBytes));
      return;
    }
    const generation = loadGenerationRef.current;
    const isCurrent = () => generation === loadGenerationRef.current;
    deferredBufferRef.current = null;
    setDeferredLoadFileSize(null);
    setIsLoading(true);
    setError(null);
    void loadPreparedWorkbook(buffer, isCurrent).catch((nextError: unknown) => {
      if (!isCurrent()) return;
      setWorkbook(null);
      setPivotTables([]);
      setSheets([]);
      clearChartAssets();
      clearImageAssets();
      setWorkerTablesByWorkbookSheetIndex([]);
      setShouldAutoCalculate(false);
      setIsWorkerBacked(false);
      setError(nextError instanceof Error ? nextError : new Error("Could not load workbook."));
      setIsLoading(false);
    });
  }, [clearChartAssets, clearImageAssets, loadPreparedWorkbook, maxFileSizeBytes]);

  const maybeRecalculateWorkbook = React.useCallback((targetWorkbook: Workbook) => {
    if (!shouldAutoCalculate) {
      return;
    }

    const result = tryRecalculate(targetWorkbook);
    if (!result.calculated) {
      setShouldAutoCalculate(false);
    }
  }, [shouldAutoCalculate]);

  const getActiveWorksheet = React.useCallback(() => {
    if (!workbook || !activeSheet) {
      return null;
    }

    return workbook.getSheet(activeSheet.workbookSheetIndex);
  }, [activeSheet, workbook]);

  const getFormControlWorksheet = React.useCallback((sheetIndex = activeSheetIndex) => {
    const targetSheet = sheets[sheetIndex];
    if (!workbook || !targetSheet) {
      return null;
    }
    try {
      return {
        workbookSheetIndex: targetSheet.workbookSheetIndex,
        worksheet: workbook.getSheet(targetSheet.workbookSheetIndex)
      };
    } catch {
      return null;
    }
  }, [activeSheetIndex, sheets, workbook]);

  const tables = React.useMemo(
    () => (
      isWorkerBacked
        ? workerTablesByWorkbookSheetIndex[activeSheet?.workbookSheetIndex ?? -1] ?? []
        : mapWorksheetTables(getActiveWorksheet(), activeSheet?.autoFilterRanges ?? [])
    ),
    [activeSheet?.autoFilterRanges, activeSheet?.workbookSheetIndex, getActiveWorksheet, isWorkerBacked, revision, workerTablesByWorkbookSheetIndex]
  );

  const getCellSnapshotAsync = React.useCallback((workbookSheetIndex: number, row: number, col: number) => {
    if (!isWorkerBacked) {
      return Promise.resolve({
        displayValue: "",
        formula: ""
      });
    }

    return getWorkerClient().getCellSnapshot(workbookSheetIndex, row, col, locale);
  }, [getWorkerClient, isWorkerBacked, locale]);

  const getRowsBatchAsync = React.useCallback((workbookSheetIndex: number, startRow: number, rowCount: number) => {
    if (!isWorkerBacked) {
      return Promise.resolve(null);
    }

    return getWorkerClient().getRowsBatch(workbookSheetIndex, startRow, rowCount, locale);
  }, [getWorkerClient, isWorkerBacked, locale]);

  const getAutofitCellsAsync = React.useCallback((workbookSheetIndex: number, axis: "column" | "row", index: number) => (
    getWorkerClient().getAutofitCells(workbookSheetIndex, axis, index, locale)
  ), [getWorkerClient, locale]);

  const visibleSheetIndexByWorkbookSheetIndex = React.useMemo(
    () => new Map(sheets.map((sheet, index) => [sheet.workbookSheetIndex, index])),
    [sheets]
  );

  const mapPublicChart = React.useCallback((chart: XlsxChart) => {
    const visibleSheetIndex = visibleSheetIndexByWorkbookSheetIndex.get(chart.workbookSheetIndex);
    return {
      ...chart,
      sheetIndex: visibleSheetIndex ?? chart.workbookSheetIndex
    };
  }, [visibleSheetIndexByWorkbookSheetIndex]);

  const mapPublicImage = React.useCallback((image: XlsxImage) => {
    const visibleSheetIndex = visibleSheetIndexByWorkbookSheetIndex.get(image.workbookSheetIndex);
    return {
      ...image,
      sheetIndex: visibleSheetIndex ?? image.workbookSheetIndex
    };
  }, [visibleSheetIndexByWorkbookSheetIndex]);

  const mapPublicFormControl = React.useCallback((control: XlsxFormControl) => {
    const visibleSheetIndex = visibleSheetIndexByWorkbookSheetIndex.get(control.workbookSheetIndex);
    return {
      ...control,
      sheetIndex: visibleSheetIndex ?? control.workbookSheetIndex
    };
  }, [visibleSheetIndexByWorkbookSheetIndex]);

  const publicChartsByWorkbookSheetIndex = React.useMemo(
    () => chartsByWorkbookSheetIndex.map((sheetCharts) => sheetCharts.map(mapPublicChart)),
    [chartsByWorkbookSheetIndex, mapPublicChart]
  );
  const publicChartById = React.useMemo(() => {
    const lookup = new Map<string, XlsxChart>();
    for (const sheetCharts of publicChartsByWorkbookSheetIndex) {
      for (const chart of sheetCharts) {
        lookup.set(chart.id, chart);
      }
    }
    return lookup;
  }, [publicChartsByWorkbookSheetIndex]);

  const getSheetCharts = React.useCallback((sheetIndex = activeSheetIndex) => {
    const targetSheet = sheets[sheetIndex];
    if (!targetSheet) {
      return [];
    }

    return publicChartsByWorkbookSheetIndex[targetSheet.workbookSheetIndex] ?? [];
  }, [activeSheetIndex, publicChartsByWorkbookSheetIndex, sheets]);

  const getChartById = React.useCallback((id: string) => {
    return publicChartById.get(id) ?? null;
  }, [publicChartById]);

  const getChartsheetById = React.useCallback((id: string) => (
    chartsheets.find((chartsheet) => chartsheet.id === id) ?? null
  ), [chartsheets]);

  const charts = React.useMemo(() => {
    if (activeTab?.kind === "chartsheet" && typeof activeTab.chartsheetIndex === "number") {
      const chartsheet = chartsheets[activeTab.chartsheetIndex];
      return (chartsheet?.chartIds ?? []).map((id) => getChartById(id)).filter((value): value is XlsxChart => Boolean(value));
    }

    return getSheetCharts(activeSheetIndex);
  }, [activeSheetIndex, activeTab, chartsheets, getChartById, getSheetCharts]);

  const selectedChart = React.useMemo(
    () => (selectedChartId ? getChartById(selectedChartId) : null),
    [getChartById, selectedChartId]
  );

  React.useEffect(() => {
    if (!selectedChartId) {
      if (selectedChartElement) {
        setSelectedChartElement(null);
      }
      return;
    }

    if (!selectedChart) {
      setSelectedChartId(null);
      setSelectedChartElement(null);
      return;
    }

    if (!selectedChartElement) {
      setSelectedChartElement({ chartId: selectedChartId, kind: "chart" });
      return;
    }

    if (selectedChartElement.chartId !== selectedChartId) {
      setSelectedChartElement({ chartId: selectedChartId, kind: "chart" });
      return;
    }

    if (selectedChartElement.kind !== "chart" && selectedChartElement.kind !== "legend") {
      const selectedSeries = selectedChart.series[selectedChartElement.seriesIndex];
      if (!selectedSeries || selectedSeries.id !== selectedChartElement.seriesId) {
        setSelectedChartElement({ chartId: selectedChartId, kind: "chart" });
      }
    }
  }, [selectedChart, selectedChartElement, selectedChartId]);

  const selectChart = React.useCallback((id: string | null) => {
    setSelectedImageId(null);
    setSelectedChartId(id);
    setSelectedChartElement(id ? { chartId: id, kind: "chart" } : null);
  }, []);

  const clearSelectedChart = React.useCallback(() => {
    setSelectedChartId(null);
    setSelectedChartElement(null);
  }, []);

  const clearSelectedChartElement = React.useCallback(() => {
    setSelectedChartElement(selectedChartId ? { chartId: selectedChartId, kind: "chart" } : null);
  }, [selectedChartId]);

  const selectChartElement = React.useCallback((selection: XlsxChartElementSelection | null) => {
    setSelectedImageId(null);
    setSelectedChartId(selection?.chartId ?? null);
    setSelectedChartElement(selection);
  }, []);

  const getSheetImages = React.useCallback((sheetIndex = activeSheetIndex) => {
    const targetSheet = sheets[sheetIndex];
    if (!targetSheet) {
      return [];
    }

    return (imagesByWorkbookSheetIndex[targetSheet.workbookSheetIndex] ?? []).map(mapPublicImage);
  }, [activeSheetIndex, imagesByWorkbookSheetIndex, mapPublicImage, sheets]);

  const images = React.useMemo(() => getSheetImages(activeSheetIndex), [activeSheetIndex, getSheetImages]);

  const getSheetFormControls = React.useCallback((sheetIndex = activeSheetIndex) => {
    const targetSheet = sheets[sheetIndex];
    if (!targetSheet) {
      return [];
    }

    return (formControlsByWorkbookSheetIndex[targetSheet.workbookSheetIndex] ?? []).map(mapPublicFormControl);
  }, [activeSheetIndex, formControlsByWorkbookSheetIndex, mapPublicFormControl, sheets]);

  const formControls = React.useMemo(() => getSheetFormControls(activeSheetIndex), [activeSheetIndex, getSheetFormControls]);

  const getFormControlItems = React.useCallback((controlIndex: number, sheetIndex = activeSheetIndex) => {
    const target = getFormControlWorksheet(sheetIndex);
    if (!workbook || !target) {
      const targetSheet = sheets[sheetIndex];
      if (!targetSheet) {
        return [];
      }
      const control = (formControlsByWorkbookSheetIndex[targetSheet.workbookSheetIndex] ?? [])
        .find((entry) => entry.controlIndex === controlIndex);
      return control?.items?.slice() ?? [];
    }
    const control = target.worksheet.formControls[controlIndex];
    const kind = control?.formControl.kind;
    const inputRange = kind?.kind === "listBox" || kind?.kind === "dropdown"
      ? kind.inputRange
      : undefined;
    if (!inputRange) {
      return [];
    }
    const source = resolveWorkbookReference(workbook, target.workbookSheetIndex, inputRange);
    if (!source) {
      return [];
    }

    const items: string[] = [];
    for (let row = source.range.start.row; row <= source.range.end.row; row += 1) {
      for (let col = source.range.start.col; col <= source.range.end.col; col += 1) {
        items.push(source.worksheet.getFormattedValueAt(row, col));
      }
    }
    return items;
  }, [activeSheetIndex, formControlsByWorkbookSheetIndex, getFormControlWorksheet, sheets, workbook]);

  const getSheetShapes = React.useCallback((sheetIndex = activeSheetIndex) => {
    const targetSheet = sheets[sheetIndex];
    if (!targetSheet) {
      return [];
    }

    return (shapesByWorkbookSheetIndex[targetSheet.workbookSheetIndex] ?? []).map((shape) => {
      const visibleSheetIndex = visibleSheetIndexByWorkbookSheetIndex.get(shape.workbookSheetIndex);
      return {
        ...shape,
        sheetIndex: visibleSheetIndex ?? shape.workbookSheetIndex
      };
    });
  }, [activeSheetIndex, shapesByWorkbookSheetIndex, sheets, visibleSheetIndexByWorkbookSheetIndex]);

  const shapes = React.useMemo(() => getSheetShapes(activeSheetIndex), [activeSheetIndex, getSheetShapes]);

  const getImageById = React.useCallback((id: string) => {
    for (const sheetImages of imagesByWorkbookSheetIndex) {
      const match = sheetImages?.find((image) => image.id === id);
      if (match) {
        return mapPublicImage(match);
      }
    }

    return null;
  }, [imagesByWorkbookSheetIndex, mapPublicImage]);

  const selectedImage = React.useMemo(
    () => (selectedImageId ? getImageById(selectedImageId) : null),
    [getImageById, selectedImageId]
  );

  const selectImage = React.useCallback((id: string | null) => {
    setSelectedChartId(null);
    setSelectedChartElement(null);
    setSelectedImageId(id);
  }, []);

  const clearSelectedImage = React.useCallback(() => {
    setSelectedImageId(null);
  }, []);

  const getColumnWidthPx = React.useCallback((worksheet: ReturnType<Workbook["getSheet"]>, col: number) => {
    const sheetState = imageAssetsRef.current?.sheetStatesByWorkbookSheetIndex[activeSheet?.workbookSheetIndex ?? -1] ?? null;
    const width = worksheet.getColumnWidth(col);
    const showGridLines = activeSheet?.showGridLines ?? true;
    if (width !== undefined && width !== null) {
      return resolveRenderedSheetAxisPixels(
        resolveSheetColumnWidthPixels(width, sheetState?.columnWidthCharacterWidthPx),
        showGridLines
      );
    }

    return resolveRenderedSheetAxisPixels(
      sheetState?.colWidthOverridesPx?.[col] ?? sheetState?.defaultColWidthPx ?? DEFAULT_COL_WIDTH,
      showGridLines
    );
  }, [activeSheet?.showGridLines, activeSheet?.workbookSheetIndex]);

  const getRowHeightPx = React.useCallback((worksheet: ReturnType<Workbook["getSheet"]>, row: number) => {
    const sheetState = imageAssetsRef.current?.sheetStatesByWorkbookSheetIndex[activeSheet?.workbookSheetIndex ?? -1] ?? null;
    const height = worksheet.getRowHeight(row);
    const showGridLines = activeSheet?.showGridLines ?? true;
    if (height !== undefined && height !== null) {
      return resolveRenderedSheetAxisPixels(resolveSheetRowHeightPixels(height), showGridLines);
    }

    return resolveRenderedSheetAxisPixels(
      sheetState?.rowHeightOverridesPx?.[row] ?? sheetState?.defaultRowHeightPx ?? DEFAULT_ROW_HEIGHT,
      showGridLines
    );
  }, [activeSheet?.showGridLines, activeSheet?.workbookSheetIndex]);

  // The text Excel's number format gives a cell, before formatDisplayedCell. The formula bar and
  // cell edits compare against this, since a custom display text is not a value the user typed.
  const getStoredCellDisplayValue = React.useCallback((cell?: XlsxCellAddress | null) => {
    if (cell && activeSheet) {
      const workerSnapshot = workerCellSnapshotCacheRef.current.get(`${locale}:${activeSheet.workbookSheetIndex}:${cell.row}:${cell.col}`);
      if (workerSnapshot) {
        return workerSnapshot.displayValue;
      }
    }

    const worksheet = getActiveWorksheet();
    if (!worksheet || !cell) {
      return "";
    }

    const formula = worksheet.getFormulaAt(cell.row, cell.col);
    const cachedFormulaValue = formula ? activeSheet?.cachedFormulaValues?.[cellAddressToA1(cell)] : undefined;
    const formatted = worksheet.getFormattedValueAt(cell.row, cell.col);
    if (formatted && !(formula && cachedFormulaValue !== undefined && formatted.startsWith("#"))) {
      return localizeCellNumber(worksheet, cell.row, cell.col, decodeHtmlEntities(formatted), locale);
    }

    const calculated = worksheet.getCalculatedValueAt(cell.row, cell.col);
    if (formula && cachedFormulaValue !== undefined && calculated.is_error) {
      return cachedFormulaValue;
    }
    if (calculated.is_error) {
      return calculated.asError() ?? "";
    }
    if (calculated.is_empty) {
      return "";
    }

    return calculated.toString();
  }, [activeSheet, getActiveWorksheet, locale]);

  const getCellDisplayValue = React.useCallback((cell?: XlsxCellAddress | null) => {
    const formatted = getStoredCellDisplayValue(cell);
    if (!formatDisplayedCell || !cell || !activeSheet) return formatted;
    const cachedFormulaValue = activeSheet.cachedFormulaValues?.[cellAddressToA1(cell)];
    const workerSnapshot = workerCellSnapshotCacheRef.current.get(`${locale}:${activeSheet.workbookSheetIndex}:${cell.row}:${cell.col}`);
    if (workerSnapshot) {
      if (workerSnapshot.raw === undefined) return formatted;
      const formula = workerSnapshot.formula || null;
      const style = workerSnapshot.numberFormat
        ? { numberFormat: workerSnapshot.numberFormat }
        : resolveInheritedCellStyle(activeSheet, cell.row, cell.col);
      return displayedCellText(formatDisplayedCell, {
        col: cell.col,
        formatted,
        formula,
        raw: savedResultRaw(workerSnapshot.raw, formula, formatted, cachedFormulaValue),
        row: cell.row
      }, style, activeSheet);
    }

    const worksheet = getActiveWorksheet();
    if (!worksheet) return formatted;
    const formula = worksheet.getFormulaAt(cell.row, cell.col) ?? null;
    return displayedCellText(formatDisplayedCell, {
      col: cell.col,
      formatted,
      formula,
      raw: savedResultRaw(readClipboardRawValue(worksheet, cell.row, cell.col, formula !== null), formula, formatted, cachedFormulaValue),
      row: cell.row
    }, worksheet.getCellStyleAt(cell.row, cell.col) ?? resolveInheritedCellStyle(activeSheet, cell.row, cell.col), activeSheet);
  }, [activeSheet, formatDisplayedCell, getActiveWorksheet, getStoredCellDisplayValue, locale]);

  const getCellFormula = React.useCallback((cell?: XlsxCellAddress | null) => {
    if (cell && activeSheet) {
      const workerSnapshot = workerCellSnapshotCacheRef.current.get(`${locale}:${activeSheet.workbookSheetIndex}:${cell.row}:${cell.col}`);
      if (workerSnapshot) {
        return workerSnapshot.formula;
      }
    }

    const worksheet = getActiveWorksheet();
    if (!worksheet || !cell) {
      return "";
    }

    return worksheet.getFormulaAt(cell.row, cell.col) ?? "";
  }, [activeSheet, getActiveWorksheet, locale]);

  const getCopiedBands = React.useCallback(() => {
    const bands = clipboardBands(selectionRanges);
    if (!bands || !copyVisibleCellsOnly || !activeSheet) return bands;
    const rows = withoutHiddenBands(bands.rows, new Set(activeSheet.hiddenRows));
    const cols = withoutHiddenBands(bands.cols, new Set(activeSheet.hiddenCols));
    return rows.length && cols.length ? { rows, cols } : null;
  }, [activeSheet, copyVisibleCellsOnly, selectionRanges]);

  const getClipboardData = React.useCallback((options?: XlsxCopyOptions): XlsxClipboardData | null => {
    const worksheet = getActiveWorksheet();
    const bands = getCopiedBands();
    if (!worksheet || !bands) return null;
    const formatCell = options?.formatCell ?? formatCopiedCellRef.current;

    const rows: string[] = [];
    const htmlRows: string[] = [];
    const payload: ClipboardPayload = {
      cells: [],
      cols: bands.cols.reduce((total, band) => total + band.end - band.start + 1, 0),
      merges: [],
      rows: bands.rows.reduce((total, band) => total + band.end - band.start + 1, 0)
    };

    for (const { index: row, offset: rowOffset, remaining: rowsRemaining } of bandIndices(bands.rows)) {
      const textCells: string[] = [];
      const htmlCells: string[] = [];

      for (const { index: col, offset: colOffset, remaining: colsRemaining } of bandIndices(bands.cols)) {
        if (worksheet.isMergedSecondary(row, col)) {
          textCells.push("");
          continue;
        }

        const formula = worksheet.getFormulaAt(row, col) ?? null;
        const value = getStoredCellDisplayValue({ row, col });
        const merge = worksheet.getMergeSpan(row, col) as
          | { colSpan?: number; rowSpan?: number }
          | null
          | undefined;
        const rawStyle = (
          worksheet.getCellStyleAt(row, col) as Record<string, unknown> | null | undefined
        ) ?? resolveInheritedCellStyle(activeSheet, row, col);
        const cellStyles: string[] = [
          "padding:2px 4px",
          "white-space:pre-wrap",
          "vertical-align:top"
        ];

        const fill = rawStyle?.fill as Record<string, unknown> | undefined;
        if (fill) {
          const fillStyle = resolveWorkbookFillStyle(fill, activeSheet?.themePalette);
          if (fillStyle.backgroundColor && fillStyle.backgroundColor.toLowerCase() !== "#ffffff") {
            cellStyles.push(`background-color:${fillStyle.backgroundColor}`);
          }
          if (fillStyle.backgroundImage) {
            cellStyles.push(`background-image:${fillStyle.backgroundImage}`);
          }
        }

        const font = rawStyle?.font as Record<string, unknown> | undefined;
        if (font) {
          if (font.bold) {
            cellStyles.push("font-weight:700");
          }
          if (font.italic) {
            cellStyles.push("font-style:italic");
          }
          if (font.underline && font.underline !== "none") {
            cellStyles.push("text-decoration:underline");
          }
          if (font.strikethrough) {
            cellStyles.push("text-decoration:line-through");
          }
          const fontColor = resolveWorkbookColor(font.color as Record<string, unknown> | undefined, activeSheet?.themePalette);
          if (fontColor) {
            cellStyles.push(`color:${fontColor}`);
          }
          if (typeof font.size === "number") {
            cellStyles.push(`font-size:${font.size}pt`);
          }
        }

        const alignment = rawStyle?.alignment as Record<string, unknown> | undefined;
        if (alignment?.horizontal && alignment.horizontal !== "general") {
          cellStyles.push(`text-align:${String(alignment.horizontal)}`);
        }
        if (alignment?.wrapText) {
          cellStyles.push("white-space:pre-wrap");
          cellStyles.push("word-break:break-word");
        }

        const border = rawStyle?.border as Record<string, Record<string, unknown>> | undefined;
        if (border?.top?.style && border.top.style !== "none") {
          cellStyles.push(`border-top:${mapBorder(border.top as { color?: { hex?: string }; style: string })}`);
        }
        if (border?.right?.style && border.right.style !== "none") {
          cellStyles.push(`border-right:${mapBorder(border.right as { color?: { hex?: string }; style: string })}`);
        }
        if (border?.bottom?.style && border.bottom.style !== "none") {
          cellStyles.push(`border-bottom:${mapBorder(border.bottom as { color?: { hex?: string }; style: string })}`);
        }
        if (border?.left?.style && border.left.style !== "none") {
          cellStyles.push(`border-left:${mapBorder(border.left as { color?: { hex?: string }; style: string })}`);
        }

        const rowSpan = Math.min(merge?.rowSpan ?? 1, rowsRemaining);
        const colSpan = Math.min(merge?.colSpan ?? 1, colsRemaining);
        const raw = readClipboardRawValue(worksheet, row, col, formula !== null);
        // A formula the engine cannot evaluate displays the result saved in the file.
        const showsSavedResult = typeof raw === "string" && formula !== null &&
          value === activeSheet?.cachedFormulaValues?.[cellAddressToA1({ row, col })];
        const copiedCell = { col, formatted: value, formula, raw: showsSavedResult ? value : raw, row };
        const shown = displayedCellText(formatDisplayedCell, copiedCell, rawStyle, activeSheet);
        const text = copiedCellText(formatCell, { ...copiedCell, formatted: shown }, rawStyle);

        payload.cells.push({
          colOffset,
          formula,
          from: options?.cut ? undefined : { row, col },
          numberFormat: clipboardNumberFormat(rawStyle),
          raw,
          rowOffset,
          value
        });

        if (rowSpan > 1 || colSpan > 1) {
          payload.merges.push({
            colOffset,
            colSpan,
            rowOffset,
            rowSpan
          });
        }

        textCells.push(quoteClipboardField(text));
        htmlCells.push(
          `<td${rowSpan > 1 ? ` rowspan="${rowSpan}"` : ""}${colSpan > 1 ? ` colspan="${colSpan}"` : ""} style="${escapeHtml(cellStyles.join(";"))}">${escapeHtml(text)}</td>`
        );
      }

      rows.push(textCells.join("\t"));
      htmlRows.push(`<tr>${htmlCells.join("")}</tr>`);
    }

    return {
      html: `<table style="border-collapse:collapse">${htmlRows.join("")}</table>`,
      structured: JSON.stringify(payload),
      text: rows.join("\n")
    };
  }, [activeSheet, formatDisplayedCell, getActiveWorksheet, getCopiedBands, getStoredCellDisplayValue]);

  React.useEffect(() => {
    if (!isWorkerBacked || !deferredMetadataSheet || !deferredMetadataCell) {
      return;
    }

    const cacheKey = `${locale}:${deferredMetadataSheet.workbookSheetIndex}:${deferredMetadataCell.row}:${deferredMetadataCell.col}`;
    if (workerCellSnapshotCacheRef.current.has(cacheKey)) {
      return;
    }

    let isCurrent = true;
    void getCellSnapshotAsync(deferredMetadataSheet.workbookSheetIndex, deferredMetadataCell.row, deferredMetadataCell.col)
      .then((snapshot) => {
        if (!isCurrent) {
          return;
        }

        workerCellSnapshotCacheRef.current.set(cacheKey, snapshot);
        setWorkerCellSnapshotRevision((current) => current + 1);
      })
      .catch(() => {
        if (!isCurrent) {
          return;
        }

        workerCellSnapshotCacheRef.current.set(cacheKey, {
          displayValue: "",
          formula: ""
        });
        setWorkerCellSnapshotRevision((current) => current + 1);
      });

    return () => {
      isCurrent = false;
    };
  }, [deferredMetadataCell, deferredMetadataSheet, getCellSnapshotAsync, isWorkerBacked, locale]);

  const activeCellAddress = React.useMemo(() => (activeCell ? cellAddressToA1(activeCell) : null), [activeCell]);
  const selectedRangeAddress = React.useMemo(() => selectionRanges.map(rangeToA1).join(",") || null, [selectionRanges]);
  const selectedValue = React.useMemo(
    () => getStoredCellDisplayValue(deferredMetadataCell),
    [deferredMetadataCell, getStoredCellDisplayValue, revision, workerCellSnapshotRevision]
  );
  const selectedCellFormula = React.useMemo(
    () => getCellFormula(deferredMetadataCell),
    [deferredMetadataCell, getCellFormula, revision, workerCellSnapshotRevision]
  );
  const getChartSeriesFormula = React.useCallback((chartId: string, seriesIndex: number) => (
    buildChartSeriesFormula(getChartById(chartId), seriesIndex)
  ), [getChartById]);
  const selectedChartFormula = React.useMemo(() => {
    if (
      !selectedChartElement
      || selectedChartElement.kind === "chart"
      || selectedChartElement.kind === "legend"
      || selectedChartElement.seriesIndex < 0
    ) {
      return null;
    }

    return getChartSeriesFormula(selectedChartElement.chartId, selectedChartElement.seriesIndex);
  }, [getChartSeriesFormula, selectedChartElement]);
  const selectedFormulaTarget = React.useMemo(() => {
    if (selectedChartFormula && selectedChartElement && selectedChartElement.kind !== "chart" && selectedChartElement.kind !== "legend") {
      return {
        chartId: selectedChartElement.chartId,
        kind: "chartSeries" as const,
        seriesId: selectedChartElement.seriesId,
        seriesIndex: selectedChartElement.seriesIndex
      };
    }

    return {
      cell: deferredMetadataCell,
      kind: "cell" as const
    };
  }, [deferredMetadataCell, selectedChartElement, selectedChartFormula]);
  const selectedFormula = selectedChartFormula ?? selectedCellFormula;
  const isLoadDeferred = deferredLoadFileSize !== null;
  const canLoadDeferred = !isLoading && isLoadDeferred;
  const lastEntry = undoStackRef.current.at(-1);
  const nextEntry = redoStackRef.current.at(-1);
  const redoTurnId = nextEntry?.kind === "range-edit" || nextEntry?.kind === "snapshot" ? nextEntry.turnId : undefined;
  const undoTurnId = lastEntry?.kind === "range-edit" || lastEntry?.kind === "snapshot" ? lastEntry.turnId : undefined;
  const canUndo = !readOnly && undoStackRef.current.length > 0;
  const canRedo = !readOnly && redoStackRef.current.length > 0;

  const renderChartAsync = React.useCallback<NonNullable<XlsxViewerController["renderChartAsync"]>>((...args) => getWorkerClient().renderChart(...args), [getWorkerClient]);

  const createSavedWorkbookBytes = React.useCallback((targetWorkbook: Workbook) => {
    return getWorkerClient().exportWorkbook(targetWorkbook.exportSnapshot(), imageAssetsRef.current, sheetOriginsRef.current, exportChanges(undoStackRef.current), packageBase.current);
  }, [getWorkerClient]);

  const createHistoryEntry = React.useCallback((): SnapshotHistoryEntry | null => {
    if (!workbook) {
      return null;
    }

    return {
      kind: "snapshot",
      packageBase: packageBase.current,
      activeCell,
      activeSheetIndex,
      bytes: workbook.exportSnapshot(),
      assets: imageAssetsRef.current ? structuredClone(imageAssetsRef.current) : null,
      origins: structuredClone(sheetOriginsRef.current),
      selectionRanges,
      sortState
    };
  }, [activeCell, activeSheetIndex, selectionRanges, sortState, workbook]);

  const captureCellMutationState = React.useCallback((cell: XlsxCellAddress): CellMutationState | null => {
    const worksheet = getActiveWorksheet();
    if (!worksheet) {
      return null;
    }

    return {
      formula: worksheet.getFormulaAt(cell.row, cell.col) ?? null,
      style: worksheet.getCellStyleAt(cell.row, cell.col),
      valueSnapshot: worksheet.getValueSnapshotAt(cell.row, cell.col),
      value: worksheet.getCellAt(cell.row, cell.col).toJs()
    };
  }, [getActiveWorksheet]);

  const restoreHistoryEntry = React.useCallback(async (entry: SnapshotHistoryEntry) => {
    const wasmModule = await getSheetsWasmModule();
    const nextWorkbook = wasmModule.Workbook.fromSnapshot(entry.bytes);
    const nextImageAssets = entry.assets ? structuredClone(entry.assets) : null;
    const nextSheets = buildSheetList(
      nextWorkbook,
      nextImageAssets?.sheetStatesByWorkbookSheetIndex,
      nextImageAssets?.themePalette,
      nextImageAssets?.styleById,
      nextImageAssets?.namedCellStyleByName,
      nextImageAssets?.tableStyleByName,
      showHiddenSheets
    );
    const nextSheetIndex = Math.max(0, Math.min(entry.activeSheetIndex, Math.max(0, nextSheets.length - 1)));

    setError(null);
    setIsLoading(false);
    setImageAssets(nextImageAssets);
    packageBase.current = entry.packageBase;
    sheetOriginsRef.current = structuredClone(entry.origins);
    setWorkbook(nextWorkbook);
    setSheets(nextSheets);
    setPivotTables(readPivotTables(nextWorkbook));
    const nextChartAssets = loadWorkbookChartAssets(nextWorkbook, nextImageAssets, buildVisibleSheetIndexMap(nextSheets), showHiddenSheets);
    setChartAssets(nextChartAssets);
    setActiveSheetIndexState(nextSheetIndex);
    const nextTabIndex = nextChartAssets.tabs.findIndex((tab) => tab.kind === "sheet" && tab.sheetIndex === nextSheetIndex);
    if (nextTabIndex >= 0) {
      setActiveTabIndexState(nextTabIndex);
    }
    setActiveCell(entry.activeCell);
    setSelectionRanges(entry.selectionRanges);
    setSortState(entry.sortState);
    selectionAnchorRef.current = entry.selectionRanges.at(-1)?.start ?? entry.activeCell;
    advanceRevision(null);
  }, [setChartAssets, setImageAssets]);

  const applyCellEditHistoryEntry = React.useCallback((
    entry: CellEditHistoryEntry & { changes?: CellChange[] },
    direction: "undo" | "redo"
  ) => {
    if (!workbook) {
      return;
    }

    const worksheet = workbook.getSheet(entry.sheetIndex);
    const visibleSheetIndex = sheets.findIndex((sheet) => sheet.workbookSheetIndex === entry.sheetIndex);
    const targetState = direction === "undo" ? entry.before : entry.after;

    isApplyingHistoryRef.current = true;
    applyCellMutationState(worksheet, entry.cell, targetState);
    maybeRecalculateWorkbook(workbook);
    if (entry.changes?.[0]?.kind === "value") {
      refreshCellValue(workbook, sheets[visibleSheetIndex], entry.cell, entry.before, entry.after);
    } else {
      refreshWorkbookState(workbook);
    }

    const nextActiveCell = direction === "undo" ? entry.activeCellBefore : entry.activeCellAfter;
    const nextSelection = direction === "undo" ? entry.selectionBefore : entry.selectionAfter;
    if (visibleSheetIndex >= 0) {
      setActiveSheetIndexState(visibleSheetIndex);
    }
    setActiveCell(nextActiveCell);
    setSelectionRanges(nextSelection);
    selectionAnchorRef.current = nextSelection.at(-1)?.start ?? nextActiveCell;
    isApplyingHistoryRef.current = false;
  }, [maybeRecalculateWorkbook, refreshCellValue, refreshWorkbookState, sheets, workbook]);

  const applyRangeEditHistoryEntry = React.useCallback((
    entry: RangeEditHistoryEntry,
    direction: "undo" | "redo"
  ) => {
    if (!workbook) {
      return;
    }

    const worksheet = workbook.getSheet(entry.sheetIndex);
    const visibleSheetIndex = sheets.findIndex((sheet) => sheet.workbookSheetIndex === entry.sheetIndex);

    isApplyingHistoryRef.current = true;
    for (const mutation of entry.mutations) {
      applyCellMutationState(worksheet, mutation.cell, direction === "undo" ? mutation.before : mutation.after);
    }
    setSortState(direction === "undo" ? entry.sortStateBefore : entry.sortStateAfter);
    maybeRecalculateWorkbook(workbook);
    refreshWorkbookState(workbook);

    const nextActiveCell = direction === "undo" ? entry.activeCellBefore : entry.activeCellAfter;
    const nextSelection = direction === "undo" ? entry.selectionBefore : entry.selectionAfter;
    if (visibleSheetIndex >= 0) {
      setActiveSheetIndexState(visibleSheetIndex);
    }
    setActiveCell(nextActiveCell);
    setSelectionRanges(nextSelection);
    selectionAnchorRef.current = nextSelection.at(-1)?.start ?? nextActiveCell;
    isApplyingHistoryRef.current = false;
  }, [maybeRecalculateWorkbook, refreshWorkbookState, sheets, workbook]);

  const recordHistoryBeforeMutation = React.useCallback(() => {
    if (isApplyingHistoryRef.current) {
      return;
    }

    const snapshot = createHistoryEntry();
    if (!snapshot) {
      return;
    }

    pushHistoryEntry(undoStackRef.current, snapshot);
    redoStackRef.current = [];
    setHistoryRevision((current) => current + 1);
  }, [createHistoryEntry]);

  const getPivotSourceFields = React.useCallback((source: XlsxPivotSource) => {
    if (!workbook) throw new Error("Load an editable workbook to inspect a pivot source.");
    return pivotWorkbook(workbook).getPivotSourceFields(source);
  }, [workbook]);

  const getPivotTableAtCell = React.useCallback((cell: XlsxCellAddress, sheetName = activeSheet?.name) => (
    findIntersectingPivot(pivotTables, sheetName, { start: cell, end: cell })
  ), [activeSheet?.name, pivotTables]);

  React.useEffect(() => {
    const insidePivot = activeCell && !selectedChartId && !selectedImageId && getPivotTableAtCell(activeCell);
    setPivotFieldListVisibleState(Boolean(pivotFieldListRequestedRef.current && insidePivot));
  }, [activeCell?.row, activeCell?.col, activeSheet?.name, getPivotTableAtCell, selectedChartId, selectedImageId]);

  const intersectsPivot = React.useCallback((range: XlsxCellRange) => (
    Boolean(findIntersectingPivot(pivotTables, activeSheet?.name, range))
  ), [activeSheet?.name, pivotTables]);

  const calculateForPivotMutation = React.useCallback((target: Workbook, preserveSavedValues = true) => {
    const snapshot = preserveSavedValues ? target.exportSnapshot() : null;
    const result = safeCalculate(target, snapshot ? { reparse: () => (target.constructor as typeof Workbook).fromSnapshot(snapshot) } : {});
    if (!result.calculated) {
      if (result.workbook !== target) result.workbook.free();
      throw new Error("The workbook formulas could not be recalculated safely. The pivot table and existing values have been kept.");
    }
  }, []);

  const commitPivotMutation = React.useCallback(<T,>(mutate: (target: Workbook) => T, recalculate = true): T => {
    if (readOnly) throw new Error("Enable editing to change pivot tables.");
    if (!workbook) throw new Error("Load a workbook before changing pivot tables.");
    const before = createHistoryEntry();
    const next = (workbook.constructor as typeof Workbook).fromSnapshot(before?.bytes ?? workbook.exportSnapshot());
    let result: T;
    try {
      if (recalculate) calculateForPivotMutation(next);
      result = mutate(next);
      if (recalculate) calculateForPivotMutation(next, false);
    } catch (error) {
      next.free();
      throw error;
    }
    if (before) {
      pushHistoryEntry(undoStackRef.current, before);
      redoStackRef.current = [];
      setHistoryRevision(current => current + 1);
    }
    if (recalculate) {
      for (const sheet of imageAssetsRef.current?.sheetStatesByWorkbookSheetIndex ?? []) if (sheet) sheet.cachedFormulaValues = {};
    }
    setWorkbook(next);
    refreshWorkbookState(next);
    return result;
  }, [calculateForPivotMutation, createHistoryEntry, readOnly, refreshWorkbookState, workbook]);

  const upsertPivotTable = React.useCallback((input: XlsxPivotTableInput) => {
    return commitPivotMutation(target => pivotWorkbook(target).upsertPivotTable(input));
  }, [commitPivotMutation]);

  const refreshPivotTable = React.useCallback((id: string) => (
    commitPivotMutation(target => pivotWorkbook(target).refreshPivotTable(id), true)
  ), [commitPivotMutation]);

  const createPivotChart = React.useCallback((id: string, options: XlsxPivotChartInput = {}) => (
    commitPivotMutation(target => pivotWorkbook(target).createPivotChart(id, { ...options, workbookName: `${fileStem(displayFileName)}.xlsx` }), false)
  ), [commitPivotMutation, displayFileName]);

  const togglePivotGroup = React.useCallback((id: string, toggle: XlsxPivotToggle) => {
    const pivot = pivotTables.find(item => item.id === id);
    if (!pivot) throw new Error("The pivot table no longer exists.");
    return upsertPivotTable({
      ...pivot,
      [toggle.axis]: pivot[toggle.axis].map((field, depth) => field.field === toggle.field && (toggle.depth === undefined || toggle.depth === depth) ? {
        ...field,
        collapsed: field.collapsed.includes(toggle.key) ? field.collapsed.filter(key => key !== toggle.key) : [...field.collapsed, toggle.key]
      } : field)
    });
  }, [pivotTables, upsertPivotTable]);

  const removePivotTable = React.useCallback((id: string) => {
    if (!pivotTables.some(pivot => pivot.id === id)) return false;
    return commitPivotMutation(target => pivotWorkbook(target).removePivotTable(id));
  }, [commitPivotMutation, pivotTables]);

  const refreshAllPivotTables = React.useCallback(() => {
    if (readOnly) throw new Error("Enable editing to refresh pivot tables.");
    if (!workbook) throw new Error("Load a workbook before refreshing pivot tables.");
    if (!pivotTables.length) return [];
    const before = createHistoryEntry();
    const next = (workbook.constructor as typeof Workbook).fromSnapshot(workbook.exportSnapshot());
    try {
      calculateForPivotMutation(next);
      const engine = pivotWorkbook(next);
      for (const pivot of engine.pivotTables) {
        engine.refreshPivotTable(pivot.id);
        calculateForPivotMutation(next, false);
      }
    } catch (error) {
      next.free();
      throw error;
    }
    if (before) {
      pushHistoryEntry(undoStackRef.current, before);
      redoStackRef.current = [];
      setHistoryRevision(current => current + 1);
    }
    for (const sheet of imageAssetsRef.current?.sheetStatesByWorkbookSheetIndex ?? []) if (sheet) sheet.cachedFormulaValues = {};
    setWorkbook(next);
    refreshWorkbookState(next);
    return pivotWorkbook(next).pivotTables;
  }, [calculateForPivotMutation, createHistoryEntry, pivotTables.length, readOnly, refreshWorkbookState, workbook]);

  const pivotDrillDown = React.useCallback((id: string, row: number, col: number) => {
    if (!workbook) throw new Error("Load an editable workbook to inspect pivot details.");
    return pivotWorkbook(workbook).pivotDrillDown(id, row, col);
  }, [workbook]);

  const showPivotDetails = React.useCallback((id: string, row: number, col: number) => {
    if (readOnly) throw new Error("Enable editing to create a details worksheet.");
    if (!workbook) throw new Error("Load a workbook before inspecting pivot details.");
    const details = pivotWorkbook(workbook).pivotDrillDown(id, row, col);
    if (!details.rows.length) throw new Error("This pivot cell has no source records to display.");
    const before = createHistoryEntry();
    const next = (workbook.constructor as typeof Workbook).fromSnapshot(workbook.exportSnapshot());
    let name = "Details";
    let suffix = 2;
    while (next.sheetNames.some(sheet => sheet.toLowerCase() === name.toLowerCase())) name = `Details ${suffix++}`;
    try {
      const sheet = next.getSheet(next.addSheet(name));
      for (let col = 0; col < details.fields.length; col++) {
        sheet.setCell(cellAddressToA1({ row: 0, col }), details.fields[col]);
        sheet.setCellStyleAt(0, col, { font: { bold: true } });
      }
      for (let row = 0; row < details.rows.length; row++) {
        for (let col = 0; col < details.fields.length; col++) {
          sheet.setCell(cellAddressToA1({ row: row + 1, col }), details.rows[row][col] ?? "");
        }
      }
    } catch (error) {
      next.free();
      throw error;
    }
    if (before) {
      pushHistoryEntry(undoStackRef.current, before);
      redoStackRef.current = [];
      setHistoryRevision(current => current + 1);
    }
    sheetOriginsRef.current = [...sheetOriginsRef.current, null];
    setWorkbook(next);
    refreshWorkbookState(next);
    setActiveSheetIndexState(sheets.length);
    setActiveTabIndexState(tabs.length);
    return name;
  }, [createHistoryEntry, readOnly, refreshWorkbookState, sheets.length, tabs.length, workbook]);

  const addFormControl = React.useCallback((input: XlsxFormControlInput, sheetIndex = activeSheetIndex) => {
    const target = getFormControlWorksheet(sheetIndex);
    if (readOnly || !workbook || !target) {
      return null;
    }
    if (formControlLinkTouchesPivot(workbook, pivotTables, target.workbookSheetIndex, xlsxFormControlKindToDukeKind(input.kind))) {
      return null;
    }

    recordHistoryBeforeMutation();
    target.worksheet.addDrawing(xlsxFormControlInputToDukeDrawing(input));
    const controlIndex = target.worksheet.formControlCount - 1;
    const addedControl = target.worksheet.formControls[controlIndex];
    const addedKind = addedControl?.formControl.kind;
    if (addedControl && (addedKind?.kind === "checkbox" || addedKind?.kind === "optionButton")) {
      target.worksheet.setFormControlCheckState(addedControl.drawingPath, addedKind.state);
    } else if (addedKind?.kind === "groupBox") {
      reconcileCheckedOptionButtons(target.worksheet);
    } else if (addedKind && "cellLink" in addedKind && addedKind.cellLink) {
      workbook.syncFormControls();
    }
    maybeRecalculateWorkbook(workbook);
    refreshWorkbookState(workbook);
    return controlIndex;
  }, [activeSheetIndex, getFormControlWorksheet, maybeRecalculateWorkbook, pivotTables, readOnly, recordHistoryBeforeMutation, refreshWorkbookState, workbook]);

  const updateFormControl = React.useCallback((
    controlIndex: number,
    patch: XlsxFormControlPatch,
    sheetIndex = activeSheetIndex
  ) => {
    const target = getFormControlWorksheet(sheetIndex);
    const currentControl = target?.worksheet.formControls[controlIndex];
    if (readOnly || !workbook || !target || !currentControl) {
      return false;
    }

    const currentInput = formControlInputFromDukeControl(currentControl);
    if (currentInput.kind !== "formControl" || !currentControl.anchor) {
      return false;
    }
    const nextAnchor = patch.anchor
      ? xlsxAnchorToDukeDrawingAnchor(
          patch.anchor,
          patch.editAs ?? (currentControl.anchor.type === "twoCell" ? currentControl.anchor.editAs : undefined)
        )
      : patch.editAs !== undefined && currentControl.anchor.type === "twoCell"
        ? { ...currentControl.anchor, editAs: patch.editAs }
        : currentControl.anchor;
    let nextKind = patch.kind
      ? xlsxFormControlKindToDukeKind(patch.kind)
      : dukeFormControlKindToInput(currentControl.formControl.kind);
    if (formControlInteractionChanged(currentControl.formControl.kind, nextKind)
      && formControlLinkTouchesPivot(workbook, pivotTables, target.workbookSheetIndex, nextKind)) {
      return false;
    }
    if (currentControl.formControl.kind.kind === "unknown" && nextKind.kind === "unknown") {
      nextKind = {
        ...nextKind,
        legacyObjectType: nextKind.legacyObjectType ?? currentControl.formControl.kind.legacyObjectType
      };
    }
    const patchedRawObj = patch.kind?.kind === "editbox" || patch.kind?.kind === "unknown"
      ? patch.kind.rawObj
      : undefined;
    const patchedRawProperties = patch.kind?.kind === "editbox" || patch.kind?.kind === "unknown"
      ? patch.kind.rawProperties
      : undefined;
    const nextInput: DukeFormControlDrawingInput = {
      altText: "altText" in patch ? patch.altText : currentControl.altText,
      anchor: nextAnchor,
      formControl: {
        ...currentInput.formControl,
        kind: nextKind,
        macroName: "macroName" in patch ? patch.macroName : currentControl.formControl.macroName,
        rawClientData: "rawClientData" in patch ? patch.rawClientData : currentControl.formControl.rawClientData,
        rawObj: patchedRawObj ?? currentControl.formControl.rawObj,
        rawProperties: patchedRawProperties ?? currentControl.formControl.rawProperties
      },
      hidden: "hidden" in patch ? patch.hidden : currentControl.hidden,
      kind: "formControl",
      locked: "locked" in patch ? patch.locked : currentControl.locked,
      name: "name" in patch ? patch.name : currentControl.name,
      printable: "printable" in patch ? patch.printable : currentControl.printable,
      title: "title" in patch ? patch.title : currentControl.title
    };

    recordHistoryBeforeMutation();
    target.worksheet.setDrawing(currentControl.drawingPath, nextInput);
    const updatedControl = target.worksheet.formControls[controlIndex];
    const updatedKind = updatedControl?.formControl.kind;
    const interactionChanged = updatedKind
      ? formControlInteractionChanged(currentControl.formControl.kind, updatedKind)
      : false;
    const groupTopologyChanged = patch.anchor !== undefined || (
      updatedKind !== undefined
      && updatedKind.kind !== currentControl.formControl.kind.kind
      && (updatedKind.kind === "groupBox" || currentControl.formControl.kind.kind === "groupBox")
    );
    if (interactionChanged && updatedControl && (updatedKind?.kind === "checkbox" || updatedKind?.kind === "optionButton")) {
      target.worksheet.setFormControlCheckState(updatedControl.drawingPath, updatedKind.state);
    } else if (groupTopologyChanged) {
      reconcileCheckedOptionButtons(target.worksheet);
    } else if (interactionChanged && updatedKind && "cellLink" in updatedKind && updatedKind.cellLink) {
      workbook.syncFormControls();
    }
    maybeRecalculateWorkbook(workbook);
    refreshWorkbookState(workbook);
    return true;
  }, [activeSheetIndex, getFormControlWorksheet, maybeRecalculateWorkbook, pivotTables, readOnly, recordHistoryBeforeMutation, refreshWorkbookState, workbook]);

  const removeFormControl = React.useCallback((controlIndex: number, sheetIndex = activeSheetIndex) => {
    const target = getFormControlWorksheet(sheetIndex);
    if (readOnly || !workbook || !target || !target.worksheet.formControls[controlIndex]) {
      return false;
    }

    recordHistoryBeforeMutation();
    const removedControl = target.worksheet.formControls[controlIndex]!;
    const removedKind = removedControl.formControl.kind.kind;
    target.worksheet.removeDrawing(removedControl.drawingPath);
    if (removedKind === "groupBox" || removedKind === "optionButton") {
      reconcileCheckedOptionButtons(target.worksheet);
      maybeRecalculateWorkbook(workbook);
    }
    refreshWorkbookState(workbook);
    return true;
  }, [activeSheetIndex, getFormControlWorksheet, maybeRecalculateWorkbook, readOnly, recordHistoryBeforeMutation, refreshWorkbookState, workbook]);

  const recordCellEditHistory = React.useCallback((
    cell: XlsxCellAddress,
    before: CellMutationState,
    after: CellMutationState,
    kind?: "value" | "formula"
  ) => {
    if (!activeSheet || isApplyingHistoryRef.current) {
      return;
    }

    pushHistoryEntry(undoStackRef.current, {
      kind: "cell-edit",
      changes: kind ? [{ ...cell, sheetIndex: activeSheet.workbookSheetIndex, kind }] : undefined,
      activeCellAfter: cell,
      activeCellBefore: activeCell,
      after,
      before,
      cell,
      selectionAfter: [{ start: cell, end: cell }],
      selectionBefore: selectionRanges,
      sheetIndex: activeSheet.workbookSheetIndex
    });
    redoStackRef.current = [];
    setHistoryRevision((current) => current + 1);
  }, [activeCell, activeSheet, selectionRanges]);

  const recordRangeEditHistory = React.useCallback((
    mutations: RangeCellMutation[],
    selectionAfter: XlsxCellRange[],
    activeCellAfter: XlsxCellAddress | null,
    sortStateAfter: XlsxTableSortState | null = sortState,
    turnId?: string,
    edits?: readonly XlsxCellEdit[]
  ) => {
    if (!activeSheet || isApplyingHistoryRef.current || (mutations.length === 0 && sortStateAfter === sortState)) {
      return;
    }

    const changes = edits?.map(({ cell, kind }) => ({ ...cell, kind, sheetIndex: activeSheet.workbookSheetIndex }));
    const previous = undoStackRef.current.at(-1);
    if (turnId && previous?.kind === "range-edit" && previous.turnId === turnId &&
        previous.sheetIndex === activeSheet.workbookSheetIndex && !redoStackRef.current.length) {
      const byCell = new Map(previous.mutations.map(item => [cellAddressToA1(item.cell), item]));
      for (const item of mutations) {
        const address = cellAddressToA1(item.cell);
        const original = byCell.get(address);
        byCell.set(address, original ? { ...item, before: original.before } : item);
      }
      previous.mutations = Array.from(byCell.values());
      if (previous.changes && changes) previous.changes.push(...changes);
      else previous.changes = undefined;
      previous.activeCellAfter = activeCellAfter;
      previous.selectionAfter = selectionAfter;
      return;
    }
    pushHistoryEntry(undoStackRef.current, {
      kind: "range-edit",
      changes,
      turnId,
      activeCellAfter,
      activeCellBefore: activeCell,
      mutations,
      selectionAfter,
      selectionBefore: selectionRanges,
      sheetIndex: activeSheet.workbookSheetIndex,
      sortStateAfter,
      sortStateBefore: sortState
    });
    redoStackRef.current = [];
    setHistoryRevision((current) => current + 1);
  }, [activeCell, activeSheet, selectionRanges, sortState]);

  const sortTable = React.useCallback((tableName: string, columnIndex: number, direction: XlsxTableSortDirection) => {
    const worksheet = getActiveWorksheet();
    const targetTable = tables.find((table) => table.name === tableName || table.displayName === tableName);
    if (!worksheet || !workbook || !activeSheet || !targetTable) {
      return;
    }

    if (intersectsPivot({ start: targetTable.start, end: targetTable.end })) return;

    const dataStartRow = targetTable.start.row + Math.max(targetTable.headerRowCount, 1);
    const totalsRowOffset = targetTable.totalsRowCount;
    const dataEndRow = targetTable.end.row - totalsRowOffset;
    const startCol = targetTable.start.col;
    const endCol = targetTable.end.col;
    const sortCol = startCol + columnIndex;

    if (columnIndex < 0 || sortCol > endCol || dataStartRow > dataEndRow) {
      return;
    }

    const rows: Array<{
      cells: CellMutationState[];
      index: number;
      sortBoolean: boolean | undefined;
      sortEmpty: boolean;
      sortNumber: number | undefined;
      sortText: string;
    }> = [];

    for (let row = dataStartRow; row <= dataEndRow; row += 1) {
      const cells: CellMutationState[] = [];
      for (let col = startCol; col <= endCol; col += 1) {
        cells.push({
          formula: worksheet.getFormulaAt(row, col) ?? null,
          style: worksheet.getCellStyleAt(row, col),
          value: worksheet.getCellAt(row, col).toJs()
        });
      }

      const calculated = worksheet.getCalculatedValueAt(row, sortCol);
      const formatted = decodeHtmlEntities(worksheet.getFormattedValueAt(row, sortCol) ?? "");
      rows.push({
        cells,
        index: row,
        sortBoolean: calculated.is_boolean ? calculated.asBoolean() : undefined,
        sortEmpty: calculated.is_empty || formatted.length === 0,
        sortNumber: calculated.is_number ? calculated.asNumber() : undefined,
        sortText: calculated.is_text ? (calculated.asText() ?? formatted) : formatted
      });
    }

    const sortedRows = [...rows].sort((left, right) => {
      if (left.sortEmpty !== right.sortEmpty) {
        return left.sortEmpty ? 1 : -1;
      }

      if (left.sortNumber !== undefined && right.sortNumber !== undefined) {
        return direction === "ascending" ? left.sortNumber - right.sortNumber : right.sortNumber - left.sortNumber;
      }

      if (left.sortBoolean !== undefined && right.sortBoolean !== undefined) {
        const leftValue = left.sortBoolean ? 1 : 0;
        const rightValue = right.sortBoolean ? 1 : 0;
        return direction === "ascending" ? leftValue - rightValue : rightValue - leftValue;
      }

      const comparedText = left.sortText.localeCompare(right.sortText, undefined, { numeric: true, sensitivity: "base" });
      return direction === "ascending" ? comparedText : -comparedText;
    });

    const nextSortState = { columnIndex, direction, tableName: targetTable.name };
    if (sortedRows.every((row, index) => row.index === rows[index]?.index)) {
      if (sortState?.tableName === targetTable.name && sortState.columnIndex === columnIndex && sortState.direction === direction) {
        return;
      }
      setSortState(nextSortState);
      recordRangeEditHistory([], selectionRanges, activeCell, nextSortState);
      return;
    }

    // Cells on other sheets do not move with the row.
    const ownName = worksheet.name.toLowerCase();
    const movesWithRow = (sheetName: string | null) => sheetName === null || sheetName.toLowerCase() === ownName;
    const mutations: RangeCellMutation[] = [];
    for (let rowOffset = 0; rowOffset < rows.length; rowOffset += 1) {
      const targetRow = dataStartRow + rowOffset;
      const sourceRow = sortedRows[rowOffset];
      const beforeRow = rows[rowOffset];
      if (!sourceRow || !beforeRow) {
        continue;
      }

      for (let colOffset = 0; colOffset <= endCol - startCol; colOffset += 1) {
        const before = beforeRow.cells[colOffset];
        const source = sourceRow.cells[colOffset];
        if (!before || !source) {
          continue;
        }

        const cell = { row: targetRow, col: startCol + colOffset };
        const after = source.formula
          ? { ...source, formula: moveFormulaReferences(source.formula, { ...cell, row: sourceRow.index }, cell, movesWithRow) }
          : source;
        applyCellMutationState(worksheet, cell, after);
        mutations.push({
          after,
          before,
          cell
        });
      }
    }

    maybeRecalculateWorkbook(workbook);
    refreshWorkbookState(workbook);
    setSortState(nextSortState);
    recordRangeEditHistory(mutations, selectionRanges, activeCell, nextSortState);
  }, [
    intersectsPivot,
    activeCell,
    activeSheet,
    getActiveWorksheet,
    maybeRecalculateWorkbook,
    readOnly,
    recordRangeEditHistory,
    refreshWorkbookState,
    selectionRanges,
    sortState,
    tables,
    workbook
  ]);

  const getXlsxBytes = React.useCallback(async (): Promise<Uint8Array | null> => {
    if (!workbook) {
      return null;
    }

    return createSavedWorkbookBytes(workbook);
  }, [createSavedWorkbookBytes, workbook]);

  const exportXlsx = React.useCallback(async () => {
    const bytes = await getXlsxBytes();
    if (!bytes) {
      return;
    }

    downloadBytes(bytes, `${fileStem(displayFileName)}.xlsx`, XLSX_MIME_TYPE);
  }, [displayFileName, getXlsxBytes]);

  const download = React.useCallback(async () => {
    if (workbook) {
      await exportXlsx();
    } else if (file) {
      downloadArrayBuffer(file, displayFileName);
    } else if (src) {
      downloadUrl(src, displayFileName);
    }
  }, [displayFileName, exportXlsx, file, src, workbook]);

  const exportCsv = React.useCallback(() => {
    if (!workbook) {
      return;
    }

    const activeSheetName = activeSheet?.name ?? "sheet";
    downloadText(workbook.saveCsvString(), `${fileStem(displayFileName)}-${activeSheetName}.csv`, CSV_MIME_TYPE);
  }, [activeSheet?.name, displayFileName, workbook]);

  const recalculate = React.useCallback(() => {
    if (!workbook) {
      return;
    }

    const result = tryRecalculate(workbook);
    if (result.calculated) {
      undoStackRef.current.archived = null;
      refreshWorkbookState(workbook);
      return;
    }

    // Trap poisons the Workbook pointer; skip refreshWorkbookState so we
    // don't crash reading cells from it.
    setShouldAutoCalculate(false);
  }, [refreshWorkbookState, workbook]);

  const applyReadOnlyResizeOverride = React.useCallback((
    axis: "column" | "row",
    indices: readonly number[],
    sizePx: number
  ) => {
    if (!activeSheet) return;
    const contentSizePx = activeSheet.officeLayout ? sizePx : resolveContentSheetAxisPixels(sizePx, activeSheet.showGridLines);
    const selected = new Set(indices);
    setSheets(current => current.map(sheet => {
      if (sheet.workbookSheetIndex !== activeSheet.workbookSheetIndex) return sheet;
      const isRow = axis === "row";
      const overrides = { ...(isRow ? sheet.rowHeightOverridesPx : sheet.colWidthOverridesPx) };
      for (const index of selected) overrides[index] = contentSizePx;
      const visible = isRow ? sheet.visibleRows : sheet.visibleCols;
      const sizes = (isRow ? sheet.rowHeights : sheet.colWidths).map((size, offset) =>
        selected.has(visible[offset]) ? contentSizePx : size);
      return isRow
        ? { ...sheet, rowHeightOverridesPx: overrides, rowHeights: sizes }
        : { ...sheet, colWidthOverridesPx: overrides, colWidths: sizes };
    }));
    advanceRevision(null);
  }, [activeSheet]);

  const canChangeVisibility = Boolean(activeSheet && !isLoading && (readOnly ? allowHideInReadOnly : workbook));
  const canChangeFreezePanes = Boolean(activeSheet && !isLoading && (readOnly ? allowFreezeInReadOnly : workbook));
  const activeLayout = activeSheet && readOnly ? readOnlyLayouts[activeSheet.workbookSheetIndex] : undefined;

  React.useEffect(() => {
    if (!activeCell || !activeLayout) return;
    const { hiddenRows, hiddenCols } = activeLayout;
    const row = hiddenRows?.has(activeCell.row)
      ? nextVisibleIndex(activeCell.row, XLSX_MAX_ROWS, index => hiddenRows.has(index)) : activeCell.row;
    const col = hiddenCols?.has(activeCell.col)
      ? nextVisibleIndex(activeCell.col, XLSX_MAX_COLUMNS, index => hiddenCols.has(index)) : activeCell.col;
    if (row === activeCell.row && col === activeCell.col) return;
    const cell = row < 0 || col < 0 ? null : { row, col };
    setActiveCell(cell);
    setSelection(cell && { start: cell, end: cell });
    selectionAnchorRef.current = cell;
  }, [activeCell, activeLayout, setSelection]);

  const setAxisHidden = React.useCallback((
    axis: "row" | "col", hidden: boolean, start?: number, end = start
  ) => {
    if (!canChangeVisibility || !activeSheet) return;
    const limit = axis === "row" ? XLSX_MAX_ROWS : XLSX_MAX_COLUMNS;
    const fromSelection = start === undefined && end === undefined;
    const ranges = fromSelection
      ? selectionRanges.map(area => ({ start: area.start[axis], end: area.end[axis] }))
      : [{ start: start ?? -1, end: end ?? -1 }];
    if (!ranges.length || ranges.some(range => !Number.isInteger(range.start) || !Number.isInteger(range.end)
      || range.start < 0 || range.end < range.start || range.end >= limit)) return;

    const sheetIndex = activeSheet.workbookSheetIndex;
    if (readOnly) {
      const key = axis === "row" ? "hiddenRows" : "hiddenCols";
      setReadOnlyLayouts(current => {
        const layout = current[sheetIndex];
        const existing = layout?.[key] ?? new Set(activeSheet[key]);
        const changes = changedVisibilityRanges(existing, ranges, hidden, fromSelection);
        if (!changes.length) return current;
        const next = new Set(existing);
        for (const range of changes) {
          for (let index = range.start; index <= range.end; index++) {
            if (hidden) next.add(index);
            else next.delete(index);
          }
        }
        return { ...current, [sheetIndex]: { ...layout, [key]: next } };
      });
      return;
    }

    if (!workbook) return;
    const worksheet = workbook.getSheet(sheetIndex);
    try {
      const existing = new Set(axis === "row" ? worksheet.hiddenRows : worksheet.hiddenColumns);
      const changes = changedVisibilityRanges(existing, ranges, hidden, fromSelection);
      if (!changes.length) return;
      recordHistoryBeforeMutation();
      for (const range of changes) {
        if (axis === "row") worksheet.setRowsHidden(range.start, range.end, hidden);
        else worksheet.setColumnsHidden(range.start, range.end, hidden);
      }
      if (hidden && activeCell && changes.some(range => range.start <= activeCell[axis] && activeCell[axis] <= range.end)) {
        const index = nextVisibleIndex(activeCell[axis], limit,
          value => axis === "row" ? worksheet.isRowHidden(value) : worksheet.isColumnHidden(value));
        if (index >= 0) {
          const cell = { ...activeCell, [axis]: index };
          setActiveCell(cell);
          setSelection({ start: cell, end: cell });
          selectionAnchorRef.current = cell;
        }
      }
      refreshWorkbookState(workbook);
    } finally {
      worksheet.free();
    }
  }, [activeCell, activeSheet, canChangeVisibility, readOnly, recordHistoryBeforeMutation, refreshWorkbookState, selectionRanges, setSelection, workbook]);

  const hideRows = React.useCallback((start?: number, end?: number) => setAxisHidden("row", true, start, end), [setAxisHidden]);
  const unhideRows = React.useCallback((start?: number, end?: number) => setAxisHidden("row", false, start, end), [setAxisHidden]);
  const hideColumns = React.useCallback((start?: number, end?: number) => setAxisHidden("col", true, start, end), [setAxisHidden]);
  const unhideColumns = React.useCallback((start?: number, end?: number) => setAxisHidden("col", false, start, end), [setAxisHidden]);

  const setFreezeBoundary = React.useCallback((cell: XlsxCellAddress) => {
    if (!canChangeFreezePanes || !activeSheet) return;
    const { row, col } = cell;
    if (!Number.isInteger(row) || row < 0 || row >= XLSX_MAX_ROWS
      || !Number.isInteger(col) || col < 0 || col >= XLSX_MAX_COLUMNS) return;
    const sheetIndex = activeSheet.workbookSheetIndex;
    if (readOnly) {
      const freezePanes = row || col ? { row, col } : null;
      setReadOnlyLayouts(current => ({ ...current, [sheetIndex]: { ...current[sheetIndex], freezePanes } }));
      return;
    }
    if (!workbook) return;
    const worksheet = workbook.getSheet(sheetIndex);
    try {
      const current = parseWorksheetFreezePanes(worksheet);
      if (row === (current?.row ?? 0) && col === (current?.col ?? 0)) return;
      recordHistoryBeforeMutation();
      worksheet.setFreezePanes(row, col);
      refreshWorkbookState(workbook);
    } finally {
      worksheet.free();
    }
  }, [activeSheet, canChangeFreezePanes, readOnly, recordHistoryBeforeMutation, refreshWorkbookState, workbook]);

  const freezeCell = resolveFreezePanesCell(activeCell, selection);
  const canFreezePanes = Boolean(canChangeFreezePanes && freezeCell && (freezeCell.row > 0 || freezeCell.col > 0));
  const freezePanes = React.useCallback((cell = freezeCell) => {
    if (cell) setFreezeBoundary(cell);
  }, [freezeCell, setFreezeBoundary]);
  const unfreezePanes = React.useCallback(() => setFreezeBoundary({ row: 0, col: 0 }), [setFreezeBoundary]);

  const resizeAxis = React.useCallback((
    axis: "row" | "column", target: number | readonly number[], sizePx: number
  ) => {
    if (!canResize || !activeSheet || !Number.isFinite(sizePx)) return;
    const indices = typeof target === "number" ? [target] : target;
    const limit = axis === "row" ? XLSX_MAX_ROWS : XLSX_MAX_COLUMNS;
    if (!indices.length || indices.some(index => !Number.isInteger(index) || index < 0 || index >= limit)) return;
    if (isWorkerBacked) {
      applyReadOnlyResizeOverride(axis, indices, sizePx);
      return;
    }
    if (!workbook) return;
    const worksheet = workbook.getSheet(activeSheet.workbookSheetIndex);
    try {
      recordHistoryBeforeMutation();
      const contentPx = resolveContentSheetAxisPixels(sizePx, activeSheet.showGridLines);
      if (axis === "row") {
        const points = activeSheet.officeLayout ? Math.max(sizePx, MIN_ROW_HEIGHT_PX) * 3 / 4 : pxToSheetRowHeight(contentPx);
        for (const index of indices) worksheet.setRowHeight(index, points);
      } else {
        const width = activeSheet.officeLayout
          ? pxToOfficeColumnWidth(sizePx, activeSheet.officeLayout.columnDigitWidthPt)
          : pxToSheetColumnWidth(contentPx, activeSheet.columnWidthCharacterWidthPx);
        for (const index of indices) worksheet.setColumnWidth(index, width);
      }
      refreshWorkbookState(workbook);
    } finally {
      worksheet.free();
    }
  }, [activeSheet, applyReadOnlyResizeOverride, canResize, isWorkerBacked, recordHistoryBeforeMutation, refreshWorkbookState, workbook]);

  const resizeColumn = React.useCallback<XlsxViewerController["resizeColumn"]>((col, widthPx) =>
    resizeAxis("column", col, widthPx), [resizeAxis]);
  const resizeRow = React.useCallback<XlsxViewerController["resizeRow"]>((row, heightPx) =>
    resizeAxis("row", row, heightPx), [resizeAxis]);

  const resolveAnchoredObjectRect = React.useCallback((
    anchor: XlsxImage["anchor"],
    worksheet: ReturnType<Workbook["getSheet"]>
  ): XlsxImageRect => {
    const resolveAxisSum = (
      index: number,
      getSize: (target: number) => number
    ) => {
      let total = 0;
      for (let cursor = 0; cursor < index; cursor += 1) {
        total += getSize(cursor);
      }
      return total;
    };

    if (anchor.kind === "absolute") {
      return {
        height: anchor.sizeEmu.cy / 9525,
        left: GRID_ROW_HEADER_WIDTH + anchor.positionEmu.x / 9525,
        top: GRID_HEADER_HEIGHT + anchor.positionEmu.y / 9525,
        width: anchor.sizeEmu.cx / 9525
      };
    }

    const left = GRID_ROW_HEADER_WIDTH + resolveAxisSum(anchor.from.col, (col) => getColumnWidthPx(worksheet, col)) + anchor.from.colOffsetEmu / 9525;
    const top = GRID_HEADER_HEIGHT + resolveAxisSum(anchor.from.row, (row) => getRowHeightPx(worksheet, row)) + anchor.from.rowOffsetEmu / 9525;

    if (anchor.kind === "one-cell") {
      return {
        height: anchor.sizeEmu.cy / 9525,
        left,
        top,
        width: anchor.sizeEmu.cx / 9525
      };
    }

    const right = GRID_ROW_HEADER_WIDTH + resolveAxisSum(anchor.to.col, (col) => getColumnWidthPx(worksheet, col)) + anchor.to.colOffsetEmu / 9525;
    const bottom = GRID_HEADER_HEIGHT + resolveAxisSum(anchor.to.row, (row) => getRowHeightPx(worksheet, row)) + anchor.to.rowOffsetEmu / 9525;

    return {
      height: Math.max(1, bottom - top),
      left,
      top,
      width: Math.max(1, right - left)
    };
  }, [getColumnWidthPx, getRowHeightPx]);

  const setChartRect = React.useCallback((id: string, rect: XlsxImageRect, layout?: XlsxDrawingLayout) => {
    const hydratedChartAssets = ensureChartAssetsHydrated(workbook, sheets);
    if (readOnly || !workbook || !activeSheet) {
      return;
    }

    const worksheet = workbook.getSheet(activeSheet.workbookSheetIndex);
    const currentChart = getChartById(id);
    if (!currentChart || currentChart.editable === false || currentChart.workbookSheetIndex !== activeSheet.workbookSheetIndex) {
      return;
    }

    const nextAnchor = rectToImageAnchor(rect, currentChart.anchor, {
      contentOffsetLeft: GRID_ROW_HEADER_WIDTH,
      contentOffsetTop: GRID_HEADER_HEIGHT,
      getColumnWidthPx: (col) => layout?.columnWidths[col] ?? getColumnWidthPx(worksheet, col),
      getRowHeightPx: (row) => layout?.rowHeights[row] ?? getRowHeightPx(worksheet, row)
    });

    if (currentChart.raw?.pivotSource && currentChart.name) {
      commitPivotMutation(target => pivotWorkbook(target).updatePivotChart(worksheet.name, currentChart.name!, {
        anchor: xlsxAnchorToDukeDrawingAnchor(nextAnchor)
      }), false);
      return;
    }
    if (!imageAssetsRef.current || !hydratedChartAssets) return;

    recordHistoryBeforeMutation();
    if (!updateWorkbookChartAnchor(imageAssetsRef.current, hydratedChartAssets, id, nextAnchor)) return;

    hydratedChartAssets.chartsByWorkbookSheetIndex = hydratedChartAssets.chartsByWorkbookSheetIndex.map((sheetCharts) => (
      sheetCharts.map((chart) => chart.id === id ? { ...chart, anchor: nextAnchor } : chart)
    ));

    setChartsByWorkbookSheetIndex((current) => current.map((sheetCharts) => (
      sheetCharts.map((chart) => chart.id === id ? { ...chart, anchor: nextAnchor } : chart)
    )));
    advanceRevision(null);
  }, [
    activeSheet,
    commitPivotMutation,
    getChartById,
    getColumnWidthPx,
    getRowHeightPx,
    ensureChartAssetsHydrated,
    readOnly,
    recordHistoryBeforeMutation,
    sheets,
    workbook
  ]);

  const setImageRect = React.useCallback((id: string, rect: XlsxImageRect, layout?: XlsxDrawingLayout) => {
    if (readOnly || !workbook || !activeSheet || !imageAssetsRef.current) {
      return;
    }

    const worksheet = workbook.getSheet(activeSheet.workbookSheetIndex);
    const currentImage = getImageById(id);
    if (!currentImage || currentImage.editable === false || currentImage.workbookSheetIndex !== activeSheet.workbookSheetIndex) {
      return;
    }

    const nextAnchor = rectToImageAnchor(rect, currentImage.anchor, {
      contentOffsetLeft: GRID_ROW_HEADER_WIDTH,
      contentOffsetTop: GRID_HEADER_HEIGHT,
      getColumnWidthPx: (col) => layout?.columnWidths[col] ?? getColumnWidthPx(worksheet, col),
      getRowHeightPx: (row) => layout?.rowHeights[row] ?? getRowHeightPx(worksheet, row)
    });

    recordHistoryBeforeMutation();
    if (!updateWorkbookImageAnchor(imageAssetsRef.current, id, nextAnchor)) {
      return;
    }

    setImagesByWorkbookSheetIndex([...imageAssetsRef.current.imagesByWorkbookSheetIndex]);
    advanceRevision(null);
  }, [
    activeSheet,
    getColumnWidthPx,
    getImageById,
    getRowHeightPx,
    readOnly,
    recordHistoryBeforeMutation,
    workbook
  ]);

  const moveChartBy = React.useCallback((id: string, deltaX: number, deltaY: number) => {
    const currentChart = getChartById(id);
    if (!currentChart || currentChart.editable === false) {
      return;
    }

    const worksheet = getActiveWorksheet();
    if (!worksheet) {
      return;
    }

    const currentRect = resolveAnchoredObjectRect(currentChart.anchor, worksheet);
    setChartRect(id, {
      ...currentRect,
      left: currentRect.left + deltaX,
      top: currentRect.top + deltaY
    });
  }, [getActiveWorksheet, getChartById, resolveAnchoredObjectRect, setChartRect]);

  const moveImageBy = React.useCallback((id: string, deltaX: number, deltaY: number) => {
    const currentImage = getImageById(id);
    if (!currentImage || currentImage.editable === false) {
      return;
    }

    const currentRect = (() => {
      const worksheet = getActiveWorksheet();
      if (!worksheet) {
        return null;
      }

      const resolveAxisSum = (
        index: number,
        getSize: (target: number) => number
      ) => {
        let total = 0;
        for (let cursor = 0; cursor < index; cursor += 1) {
          total += getSize(cursor);
        }
        return total;
      };

      if (currentImage.anchor.kind === "absolute") {
        return {
          height: currentImage.anchor.sizeEmu.cy / 9525,
          left: GRID_ROW_HEADER_WIDTH + currentImage.anchor.positionEmu.x / 9525,
          top: GRID_HEADER_HEIGHT + currentImage.anchor.positionEmu.y / 9525,
          width: currentImage.anchor.sizeEmu.cx / 9525
        };
      }

      const left = GRID_ROW_HEADER_WIDTH + resolveAxisSum(currentImage.anchor.from.col, (col) => getColumnWidthPx(worksheet, col)) + currentImage.anchor.from.colOffsetEmu / 9525;
      const top = GRID_HEADER_HEIGHT + resolveAxisSum(currentImage.anchor.from.row, (row) => getRowHeightPx(worksheet, row)) + currentImage.anchor.from.rowOffsetEmu / 9525;

      if (currentImage.anchor.kind === "one-cell") {
        return {
          height: currentImage.anchor.sizeEmu.cy / 9525,
          left,
          top,
          width: currentImage.anchor.sizeEmu.cx / 9525
        };
      }

      const right = GRID_ROW_HEADER_WIDTH + resolveAxisSum(currentImage.anchor.to.col, (col) => getColumnWidthPx(worksheet, col)) + currentImage.anchor.to.colOffsetEmu / 9525;
      const bottom = GRID_HEADER_HEIGHT + resolveAxisSum(currentImage.anchor.to.row, (row) => getRowHeightPx(worksheet, row)) + currentImage.anchor.to.rowOffsetEmu / 9525;

      return {
        height: Math.max(1, bottom - top),
        left,
        top,
        width: Math.max(1, right - left)
      };
    })();

    if (!currentRect) {
      return;
    }

    setImageRect(id, {
      ...currentRect,
      left: currentRect.left + deltaX,
      top: currentRect.top + deltaY
    });
  }, [getActiveWorksheet, getColumnWidthPx, getImageById, getRowHeightPx, setImageRect]);

  const resizeChartBy = React.useCallback((
    id: string,
    handle: XlsxImageResizeHandlePosition,
    deltaX: number,
    deltaY: number
  ) => {
    const currentChart = getChartById(id);
    if (!currentChart || currentChart.editable === false) {
      return;
    }

    const worksheet = getActiveWorksheet();
    if (!worksheet) {
      return;
    }

    const currentRect = resolveAnchoredObjectRect(currentChart.anchor, worksheet);
    setChartRect(id, resizeImageRect(currentRect, handle, deltaX, deltaY, 48));
  }, [getActiveWorksheet, getChartById, resolveAnchoredObjectRect, setChartRect]);

  const resizeImageBy = React.useCallback((
    id: string,
    handle: XlsxImageResizeHandlePosition,
    deltaX: number,
    deltaY: number
  ) => {
    const currentImage = getImageById(id);
    if (!currentImage || currentImage.editable === false) {
      return;
    }

    const worksheet = getActiveWorksheet();
    if (!worksheet) {
      return;
    }

    const resolveAxisSum = (
      index: number,
      getSize: (target: number) => number
    ) => {
      let total = 0;
      for (let cursor = 0; cursor < index; cursor += 1) {
        total += getSize(cursor);
      }
      return total;
    };

    const left = currentImage.anchor.kind === "absolute"
      ? GRID_ROW_HEADER_WIDTH + currentImage.anchor.positionEmu.x / 9525
      : GRID_ROW_HEADER_WIDTH + resolveAxisSum(currentImage.anchor.from.col, (col) => getColumnWidthPx(worksheet, col)) + currentImage.anchor.from.colOffsetEmu / 9525;
    const top = currentImage.anchor.kind === "absolute"
      ? GRID_HEADER_HEIGHT + currentImage.anchor.positionEmu.y / 9525
      : GRID_HEADER_HEIGHT + resolveAxisSum(currentImage.anchor.from.row, (row) => getRowHeightPx(worksheet, row)) + currentImage.anchor.from.rowOffsetEmu / 9525;
    const width = currentImage.anchor.kind === "two-cell"
      ? Math.max(
          1,
          GRID_ROW_HEADER_WIDTH + resolveAxisSum(currentImage.anchor.to.col, (col) => getColumnWidthPx(worksheet, col)) + currentImage.anchor.to.colOffsetEmu / 9525 - left
        )
      : currentImage.anchor.sizeEmu.cx / 9525;
    const height = currentImage.anchor.kind === "two-cell"
      ? Math.max(
          1,
          GRID_HEADER_HEIGHT + resolveAxisSum(currentImage.anchor.to.row, (row) => getRowHeightPx(worksheet, row)) + currentImage.anchor.to.rowOffsetEmu / 9525 - top
        )
      : currentImage.anchor.sizeEmu.cy / 9525;

    const nextRect = resizeImageRect({ height, left, top, width }, handle, deltaX, deltaY);
    setImageRect(id, nextRect);
  }, [getActiveWorksheet, getColumnWidthPx, getImageById, getRowHeightPx, setImageRect]);

  const transformWorkbook = React.useCallback(async (transform: Parameters<XlsxViewerController["transformWorkbook"]>[0], turnId?: string, signal?: AbortSignal) => {
    const before = createHistoryEntry();
    if (!before || !workbook || readOnly || !activeSheet) throw new Error("Workbook is not editable.");
    const epoch = ++drawingMutationEpoch.current;
    const generation = loadGenerationRef.current;
    const check = () => {
      signal?.throwIfAborted();
      const latest = drawingMutationState.current;
      if (generation !== loadGenerationRef.current || epoch !== drawingMutationEpoch.current || latest.workbook !== workbook || latest.activeSheetIndex !== before.activeSheetIndex || latest.revision !== revision || latest.readOnly) {
        throw new Error("Workbook changed during the operation.");
      }
    };
    const source = await createSavedWorkbookBytes(workbook);
    const wasm = await getSheetsWasmModule();
    check();
    configureWorkbookArchiveDecoder(wasm.decodeArchive);
    configureWorkbookXmlDecoder(wasm.parseXmlTree);
    const { bytes, activeSheetName } = transform(source, activeSheet.name, locale);
    const next = wasm.Workbook.fromBytes(bytes);
    let assets: WorkbookImageAssets | null = null;
    try {
      assets = await loadWorkbookImageAssets(bytes, next);
      check();
    } catch (error) {
      revokeWorkbookImageAssets(assets);
      next.free();
      throw error;
    }
    before.turnId = turnId;
    before.checkpoint = true;
    const last = undoStackRef.current.at(-1);
    if (!turnId || last?.kind !== "snapshot" || last.turnId !== turnId || redoStackRef.current.length) {
      pushHistoryEntry(undoStackRef.current, before);
    }
    packageBase.current = bytes;
    redoStackRef.current = [];
    setHistoryRevision(current => current + 1);
    setImageAssets(assets);
    setWorkbook(next);
    refreshWorkbookState(next);
    setSelectedImageId(null);
    setSelectedChartId(null);
    setSelectedChartElement(null);
    setSortState(null);
    const index = Math.max(0, next.sheetNames.indexOf(activeSheetName ?? activeSheet.name));
    const tabIndex = chartAssetsRef.current?.tabs.findIndex(t => t.kind === "sheet" && t.name === next.sheetNames[index]) ?? -1;
    const tab = chartAssetsRef.current?.tabs[tabIndex];
    if (tab?.kind === "sheet" && tab.sheetIndex !== undefined) {
      setActiveSheetIndexState(tab.sheetIndex);
      setActiveTabIndexState(tabIndex);
    }
  }, [activeSheet, createHistoryEntry, createSavedWorkbookBytes, locale, readOnly, refreshWorkbookState, revision, setImageAssets, workbook]);

  const commitDrawingArchiveMutation = React.useCallback(async (
    mutate: (assets: WorkbookImageAssets, charts: WorkbookChartAssets) => boolean,
    target: { kind: "image" | "chart" | "shape"; name?: string; path?: string }
  ) => {
    if (readOnly || !workbook || !imageAssetsRef.current) return false;
    const currentCharts = ensureChartAssetsHydrated(workbook, sheets);
    if (!currentCharts) return false;
    const state = drawingMutationState.current;
    const epoch = ++drawingMutationEpoch.current;
    const generation = loadGenerationRef.current;
    const before = createHistoryEntry();
    if (!before) return false;
    const assets = structuredClone(imageAssetsRef.current);
    if (!mutate(assets, structuredClone(currentCharts))) return false;
    const bytes = await getWorkerClient().exportWorkbook(before.bytes, assets, assets.sheetOrigins);
    const wasm = await getSheetsWasmModule();
    configureWorkbookArchiveDecoder(wasm.decodeArchive);
    configureWorkbookXmlDecoder(wasm.parseXmlTree);
    const next = wasm.Workbook.fromBytes(bytes);
    let nextAssets: WorkbookImageAssets | null = null;
    let published = false;
    try {
      nextAssets = await loadWorkbookImageAssets(bytes, next);
      const latest = drawingMutationState.current;
      if (epoch !== drawingMutationEpoch.current || generation !== loadGenerationRef.current || latest.workbook !== state.workbook || latest.revision !== state.revision || latest.readOnly) {
        revokeWorkbookImageAssets(nextAssets);
        next.free();
        return false;
      }
      pushHistoryEntry(undoStackRef.current, before);
      redoStackRef.current = [];
      setHistoryRevision(current => current + 1);
      drawingMutationEpoch.current++;
      published = true;
      setImageAssets(nextAssets);
      setWorkbook(next);
      refreshWorkbookState(next);
      setSelectedImageId(null);
      setSelectedChartId(null);
      setSelectedChartElement(null);
      if (target.kind === "chart") {
        const chart = chartAssetsRef.current?.chartsByWorkbookSheetIndex.flat().find(chart => target.path ? chart.chartPath === target.path : chart.name === target.name);
        setSelectedChartId(chart?.id ?? null);
        setSelectedChartElement(chart ? { kind: "chart", chartId: chart.id } : null);
      } else if (target.kind === "image") {
        const image = nextAssets?.imagesByWorkbookSheetIndex.flat().find(image => image.name === target.name);
        setSelectedImageId(image?.id ?? null);
      }
      return true;
    } catch (cause) {
      if (!published) { revokeWorkbookImageAssets(nextAssets); next.free(); }
      throw cause;
    }
  }, [createHistoryEntry, ensureChartAssetsHydrated, getWorkerClient, readOnly, refreshWorkbookState, setImageAssets, sheets, workbook]);

  const pasteDrawing = React.useCallback(async (data: DrawingClipboard): Promise<boolean> => {
    if (readOnly || !activeSheet || !workbook) return false;
    const name = `${data.kind === "chart" ? "Chart" : data.kind === "shape" ? "Shape" : "Picture"} ${crypto.randomUUID().slice(0, 8)}`;
    const cell = activeCell ?? { row: 0, col: 0 };
    const placement: XlsxImage["anchor"] = { kind: "one-cell", from: { ...cell, colOffsetEmu: 0, rowOffsetEmu: 0 }, sizeEmu: data.sizeEmu ?? { cx: 4572000, cy: 2743200 } };
    return commitDrawingArchiveMutation(assets => {
      pasteDrawingClipboard(assets, data, activeSheet.workbookSheetIndex, name, placement);
      return true;
    }, { kind: data.kind, name });
  }, [activeCell, activeSheet, commitDrawingArchiveMutation, readOnly, workbook]);

  const pasteDrawingFromClipboard = React.useCallback<XlsxViewerController["pasteDrawingFromClipboard"]>(async (input) => {
    if (readOnly || !activeSheet || !workbook) return false;
    const state = drawingMutationState.current;
    const generation = loadGenerationRef.current;
    const data = input === undefined ? (await readBrowserClipboard()).drawing
      : typeof input === "string" ? decodeExcelDrawingClipboard(input)
      : input.type.startsWith("image/") ? await imageDrawingClipboard(input)
      : decodeExcelDrawingClipboard(new Uint8Array(await input.arrayBuffer()));
    const latest = drawingMutationState.current;
    if (!data || generation !== loadGenerationRef.current || latest.workbook !== state.workbook || latest.revision !== state.revision || latest.readOnly
      || latest.activeSheetIndex !== state.activeSheetIndex || latest.activeCell?.row !== state.activeCell?.row || latest.activeCell?.col !== state.activeCell?.col) return false;
    return pasteDrawing(data);
  }, [activeSheet, pasteDrawing, readOnly, workbook]);

  const arrangeDrawing = React.useCallback<XlsxViewerController["arrangeDrawing"]>(async (kind, id, order) => {
    const assets = imageAssetsRef.current;
    const charts = ensureChartAssetsHydrated(workbook, sheets);
    const drawing = kind === "image" ? getImageById(id) : getChartById(id);
    if (readOnly || !workbook || !assets || !charts || !drawing || drawing.editable === false) return false;
    const plan = prepareDrawingOrder(assets, charts, kind, id, order);
    if (!plan) return false;
    const mapIndex = (index: number) => index === plan.from ? plan.to
      : plan.from < plan.to && index > plan.from && index <= plan.to ? index - 1
      : plan.from > plan.to && index >= plan.to && index < plan.from ? index + 1 : index;
    const chartIndices = new Map(Array.from(charts.chartOriginsById, ([chartId, origin]) => {
      const found = findDrawingAnchor(assets, charts, "chart", chartId);
      return [chartId, found && origin.workbookSheetIndex === plan.sheetIndex ? mapIndex(found.anchors.indexOf(found.anchor)) : null];
    }));
    recordHistoryBeforeMutation();
    workbook.getSheet(plan.sheetIndex).moveDrawing(plan.from, plan.to);
    plan.commit();
    const orderedCharts = [...chartIndices].filter((entry): entry is [string, number] => entry[1] !== null).sort((a, b) => a[1] - b[1]);
    orderedCharts.forEach(([chartId], index) => { charts.chartOriginsById.get(chartId)!.anchorIndex = index; });
    charts.chartsByWorkbookSheetIndex = charts.chartsByWorkbookSheetIndex.map((items, sheetIndex) => sheetIndex !== plan.sheetIndex ? items : items.map(chart => ({ ...chart, zIndex: (chartIndices.get(chart.id) ?? chart.zIndex - 1) + 1 })));
    for (const origin of assets.imageOriginsById.values()) if (origin.workbookSheetIndex === plan.sheetIndex) origin.anchorIndex = mapIndex(origin.anchorIndex);
    const updateOrder = <T extends { zIndex: number }>(items: T[][]) => items.map((sheet, index) => index !== plan.sheetIndex ? sheet : sheet.map(item => ({ ...item, zIndex: mapIndex(Math.floor(item.zIndex) - 1) + 1 + item.zIndex % 1 })));
    assets.imagesByWorkbookSheetIndex = updateOrder(assets.imagesByWorkbookSheetIndex);
    assets.shapesByWorkbookSheetIndex = updateOrder(assets.shapesByWorkbookSheetIndex);
    assets.formControlsByWorkbookSheetIndex = updateOrder(assets.formControlsByWorkbookSheetIndex);
    setImagesByWorkbookSheetIndex(assets.imagesByWorkbookSheetIndex);
    setShapesByWorkbookSheetIndex(assets.shapesByWorkbookSheetIndex);
    setFormControlsByWorkbookSheetIndex(assets.formControlsByWorkbookSheetIndex);
    setChartsByWorkbookSheetIndex(charts.chartsByWorkbookSheetIndex);
    advanceRevision(null);
    return true;
  }, [ensureChartAssetsHydrated, getChartById, getImageById, readOnly, recordHistoryBeforeMutation, sheets, workbook]);

  const changeChartType = React.useCallback<XlsxViewerController["changeChartType"]>(async (id, type) => {
    const chart = getChartById(id);
    const option = chartTypeOptions.find(option => option.id === type);
    if (readOnly || !chart || !option || chartTypeUnavailable(chart, option)) return false;
    if (chart.raw?.pivotSource) {
      if (!workbook || !chart.name) return false;
      commitPivotMutation(target => pivotWorkbook(target).updatePivotChart(workbook.getSheet(chart.workbookSheetIndex).name, chart.name!, { chartType: option.chartType }), false);
      return true;
    }
    const assets = imageAssetsRef.current;
    const charts = ensureChartAssetsHydrated(workbook, sheets);
    if (readOnly || !workbook || !assets || !charts) return false;
    const origin = charts.chartOriginsById.get(id);
    const found = findDrawingAnchor(assets, charts, "chart", id);
    if (!origin || !found) return false;
    const index = found.anchors.indexOf(found.anchor);
    const native = workbook.getSheet(chart.workbookSheetIndex).drawings[index];
    if (!native || !native.anchor || (native.kind !== "chart" && native.kind !== "chartEx")) return false;
    const nextAssets = { ...assets, archive: { ...assets.archive }, dirtyArchivePaths: new Set(assets.dirtyArchivePaths) };
    changeWorkbookChartType(nextAssets, origin, chart, option);
    recordHistoryBeforeMutation();
    const base = { anchor: native.anchor, name: native.name, hidden: native.hidden, locked: native.locked, printable: native.printable };
    const input: DukeDrawingInput = option.layout
      ? { ...base, kind: "chartEx", chartEx: { layout: option.layout, title: { text: chart.title } } }
      : { ...base, kind: "chart", chart: { ...(native.kind === "chart" ? native.chart : {}), chartType: option.chartType } };
    workbook.getSheet(chart.workbookSheetIndex).setDrawing([index], input);
    assets.archive = nextAssets.archive;
    assets.dirtyArchivePaths = nextAssets.dirtyArchivePaths;
    origin.chartKind = option.layout ? "modern" : "classic";
    const nextChart = refreshChartRenderSource({ ...chart, chartType: option.chartType, chartExLayout: option.layout, is3d: option.is3d, typeGroups: undefined }, assets, workbook);
    charts.chartsByWorkbookSheetIndex = charts.chartsByWorkbookSheetIndex.map(items => items.map(item => item.id === id ? nextChart : item));
    setChartsByWorkbookSheetIndex(charts.chartsByWorkbookSheetIndex);
    setSelectedChartElement({ kind: "chart", chartId: id });
    advanceRevision(null);
    return true;
  }, [commitPivotMutation, ensureChartAssetsHydrated, getChartById, readOnly, recordHistoryBeforeMutation, sheets, workbook]);

  const updateChart = React.useCallback((id: string, patch: Partial<XlsxChart>) => {
    const currentChart = getChartById(id);
    const hydratedChartAssets = ensureChartAssetsHydrated(workbook, sheets);
    if (readOnly || !currentChart) {
      return;
    }

    if (currentChart.raw?.pivotSource) {
      if (!workbook || !currentChart.name) return;
      if (Object.keys(patch).some(key => !["title", "chartType", "anchor"].includes(key))) {
        throw new Error("Change PivotChart data through the pivot table field settings.");
      }
      const sheetName = workbook.getSheet(currentChart.workbookSheetIndex).name;
      commitPivotMutation(target => pivotWorkbook(target).updatePivotChart(sheetName, currentChart.name!, {
        title: patch.title,
        chartType: patch.chartType,
        anchor: patch.anchor ? xlsxAnchorToDukeDrawingAnchor(patch.anchor) : undefined
      }), false);
      return;
    }

    recordHistoryBeforeMutation();
    if (patch.anchor && imageAssetsRef.current && hydratedChartAssets) {
      updateWorkbookChartAnchor(imageAssetsRef.current, hydratedChartAssets, id, patch.anchor);
    }
    if (imageAssetsRef.current && hydratedChartAssets) {
      updateWorkbookChartDefinition(imageAssetsRef.current, hydratedChartAssets, id, patch);
    }

    setChartsByWorkbookSheetIndex((current) => current.map((sheetCharts) => (
      sheetCharts.map((chart) => {
        if (chart.id !== id) return chart;
        const nextChart = { ...chart, ...patch, renderSource: patch.renderSource ?? chart.renderSource };
        return imageAssetsRef.current ? refreshChartRenderSource(nextChart, imageAssetsRef.current, workbook) : nextChart;
      })
    )));
    advanceRevision(null);
  }, [commitPivotMutation, ensureChartAssetsHydrated, getChartById, readOnly, recordHistoryBeforeMutation, sheets, workbook]);

  const setChartSeriesFormula = React.useCallback((chartId: string, seriesIndex: number, formula: string) => {
    if (readOnly) {
      return false;
    }

    const chart = getChartById(chartId);
    if (!chart || chart.editable === false || chart.raw?.pivotSource) {
      return false;
    }

    const nextChart = applyChartSeriesFormula(chart, seriesIndex, formula, workbook);
    if (!nextChart) {
      return false;
    }

    updateChart(chartId, {
      series: nextChart.series,
      typeGroups: nextChart.typeGroups,
      raw: nextChart.raw
    });
    const selectedSeries = nextChart.series[seriesIndex];
    if (selectedSeries) {
      setSelectedChartElement((current) => (
        current && current.chartId === chartId && current.kind !== "chart"
          ? {
              ...current,
              seriesId: selectedSeries.id,
              seriesIndex
            }
          : current
      ));
    }
    return true;
  }, [getChartById, readOnly, updateChart, workbook]);

  const findSelectionMerge = React.useMemo(() => createMergedRangeLookup(activeSheet?.mergedRanges ?? []), [activeSheet?.mergedRanges]);

  const selectCell = React.useCallback((cell: XlsxCellAddress, options?: { extend?: boolean }) => {
    const merged = findSelectionMerge(cell);
    const anchorCell = merged?.start ?? cell;
    setSelectedChartId(null);
    setSelectedChartElement(null);
    setSelectedImageId(null);
    setActiveCell(anchorCell);
    if (options?.extend && selectionAnchorRef.current) {
      setSelection(expandHighlightedRange(normalizeRange({ start: selectionAnchorRef.current, end: cell }), activeSheet?.mergedRanges ?? []));
      return;
    }
    selectionAnchorRef.current = anchorCell;
    setSelection(merged ?? { start: cell, end: cell });
  }, [activeSheet?.mergedRanges, findSelectionMerge]);

  const selectRanges = React.useCallback((ranges: readonly XlsxCellRange[], activeCorner: "start" | "end" = "end") => {
    const areas = ranges.reduce<XlsxCellRange[]>((previous, range) =>
      addSelectionRange(previous, normalizeRange(range)), []);
    const active = areas.at(-1);
    setSelectedChartId(null);
    setSelectedChartElement(null);
    setSelectedImageId(null);
    selectionAnchorRef.current = active?.start ?? null;
    const cell = active?.[activeCorner];
    const mergeAnchor = cell && findSelectionMerge(cell)?.start;
    setActiveCell(mergeAnchor && active && rangeContainsCell(active, mergeAnchor) ? mergeAnchor : cell ?? null);
    setSelectionRanges(areas);
  }, [findSelectionMerge]);

  const [revealCell, setRevealCell] = React.useState<XlsxCellAddress>();
  const revealRange = React.useCallback((range: XlsxCellRange) => {
    selectRanges([range], "start");
    setRevealCell({ ...range.start });
  }, [selectRanges]);

  const selectRange = React.useCallback((range: XlsxCellRange) => {
    selectRanges([expandHighlightedRange(normalizeRange(range), activeSheet?.mergedRanges ?? [])]);
  }, [activeSheet?.mergedRanges, selectRanges]);

  const clearSelection = React.useCallback(() => {
    selectionAnchorRef.current = null;
    setActiveCell(null);
    setSelection(null);
    setSelectedChartId(null);
    setSelectedChartElement(null);
    setSelectedImageId(null);
  }, []);

  const clearSelectedCells = React.useCallback(() => {
    const worksheet = getActiveWorksheet();
    if (readOnly || !worksheet || !workbook || !selectionRanges.length || selectionRanges.some(intersectsPivot)) return;
    const mutations: RangeCellMutation[] = [];
    for (const area of selectionRanges) {
      for (let row = area.start.row; row <= area.end.row; row += 1) {
        for (let col = area.start.col; col <= area.end.col; col += 1) {
          if (worksheet.isMergedSecondary(row, col)) {
            continue;
          }

          const cell = { row, col };
          const before = captureCellMutationState(cell);
          if (!before) {
            continue;
          }

          worksheet.setCell(cellAddressToA1({ row, col }), "");
          const after = captureCellMutationState(cell);
          if (!after) {
            continue;
          }
          mutations.push({
            after,
            before,
            cell
          });
        }
      }
    }

    maybeRecalculateWorkbook(workbook);
    refreshWorkbookState(workbook);
    recordRangeEditHistory(mutations, selectionRanges, activeCell);
  }, [
    intersectsPivot,
    activeCell,
    captureCellMutationState,
    getActiveWorksheet,
    maybeRecalculateWorkbook,
    readOnly,
    recordRangeEditHistory,
    refreshWorkbookState,
    selectionRanges,
    workbook
  ]);

  const setCellValue = React.useCallback((cell: XlsxCellAddress, value: string) => {
    const worksheet = getActiveWorksheet();
    if (readOnly || !worksheet || !workbook || getPivotTableAtCell(cell)) {
      return;
    }

    const before = captureCellMutationState(cell);
    if (!before) {
      return;
    }

    if (locale !== "en-US" && value === getStoredCellDisplayValue(cell)) return;
    writeValue(worksheet, cell, value, locale);
    const after = captureCellMutationState(cell);
    if (!after) {
      return;
    }
    maybeRecalculateWorkbook(workbook);
    refreshCellValue(workbook, activeSheet, cell, before, after);
    recordCellEditHistory(cell, before, after, "value");
  }, [getPivotTableAtCell, captureCellMutationState, getActiveWorksheet, getStoredCellDisplayValue, locale, maybeRecalculateWorkbook, readOnly, recordCellEditHistory, refreshCellValue, activeSheet, workbook]);

  const setCellFormula = React.useCallback((cell: XlsxCellAddress, formula: string) => {
    const worksheet = getActiveWorksheet();
    if (readOnly || !worksheet || !workbook || getPivotTableAtCell(cell)) {
      return;
    }

    const before = captureCellMutationState(cell);
    if (!before) {
      return;
    }

    writeFormula(worksheet, cell, formula);
    const after = captureCellMutationState(cell);
    if (!after) {
      return;
    }
    maybeRecalculateWorkbook(workbook);
    refreshWorkbookState(workbook);
    recordCellEditHistory(cell, before, after, "formula");
  }, [getPivotTableAtCell, captureCellMutationState, getActiveWorksheet, maybeRecalculateWorkbook, readOnly, recordCellEditHistory, refreshWorkbookState, workbook]);

  const setCellStyle = React.useCallback((cell: XlsxCellAddress, style: XlsxCellStyleInput) => {
    const worksheet = getActiveWorksheet();
    if (readOnly || !worksheet || !workbook) {
      return;
    }

    const before = captureCellMutationState(cell);
    if (!before) {
      return;
    }

    worksheet.setCellStyleAt(cell.row, cell.col, style);
    const after = captureCellMutationState(cell);
    if (!after) {
      return;
    }

    refreshWorkbookState(workbook);
    recordCellEditHistory(cell, before, after);
  }, [captureCellMutationState, getActiveWorksheet, readOnly, recordCellEditHistory, refreshWorkbookState, workbook]);

  const applyCellEdits = React.useCallback((sheetName: string, edits: readonly XlsxCellEdit[], turnId?: string) => {
    const worksheet = getActiveWorksheet();
    if (readOnly || !workbook || !worksheet || activeSheet?.name !== sheetName || activeTab?.kind !== "sheet") {
      throw new Error("The target worksheet is no longer editable.");
    }
    if (!edits.length) return;
    const originals = new Map<string, { cell: XlsxCellAddress; before: CellMutationState }>();
    for (const edit of edits) {
      validateCellEdit(worksheet, edit, Boolean(getPivotTableAtCell(edit.cell)));
      const key = cellAddressToA1(edit.cell);
      if (!originals.has(key)) originals.set(key, { cell: edit.cell, before: captureCellMutationState(edit.cell)! });
    }
    try {
      for (const edit of edits) writeCellEdit(worksheet, edit, locale);
      const mutations = Array.from(originals.values(), entry => ({ ...entry, after: captureCellMutationState(entry.cell)! }));
      maybeRecalculateWorkbook(workbook);
      refreshWorkbookState(workbook);
      recordRangeEditHistory(mutations, selectionRanges, activeCell, undefined, turnId, edits);
    } catch (error) {
      for (const { cell, before } of originals.values()) applyCellMutationState(worksheet, cell, before);
      maybeRecalculateWorkbook(workbook);
      refreshWorkbookState(workbook);
      throw error;
    }
  }, [activeCell, activeSheet, activeTab, captureCellMutationState, getActiveWorksheet, getPivotTableAtCell, locale, maybeRecalculateWorkbook, readOnly, recordRangeEditHistory, refreshWorkbookState, selectionRanges, workbook]);

  const setCellStyles = React.useCallback((updates: ReadonlyArray<{ cell: XlsxCellAddress; style: XlsxCellStyleInput }>) => {
    const worksheet = getActiveWorksheet();
    if (readOnly || !worksheet || !workbook) return;
    const beforeStates = new Map<string, { cell: XlsxCellAddress; before: CellMutationState }>();
    for (const { cell, style } of updates) {
      const key = `${cell.row}:${cell.col}`;
      if (!beforeStates.has(key)) {
        const before = captureCellMutationState(cell);
        if (!before) continue;
        beforeStates.set(key, { cell: { ...cell }, before });
      }
      worksheet.setCellStyleAt(cell.row, cell.col, style);
    }
    if (!beforeStates.size) return;
    const mutations: RangeCellMutation[] = [];
    for (const { cell, before } of beforeStates.values()) {
      const after = captureCellMutationState(cell);
      if (after) mutations.push({ cell, before, after });
    }
    refreshWorkbookState(workbook);
    recordRangeEditHistory(mutations, selectionRanges, activeCell);
  }, [activeCell, captureCellMutationState, getActiveWorksheet, readOnly, recordRangeEditHistory, refreshWorkbookState, selectionRanges, workbook]);

  const setSelectedCellValue = React.useCallback((value: string) => {
    if (!activeCell) {
      return;
    }

    setCellValue(activeCell, value);
  }, [activeCell, setCellValue]);

  const setSelectedCellFormula = React.useCallback((formula: string) => {
    if (!activeCell) {
      return;
    }

    setCellFormula(activeCell, formula);
  }, [activeCell, setCellFormula]);

  const setSelectedFormula = React.useCallback((formula: string) => {
    if (selectedFormulaTarget?.kind === "chartSeries") {
      return setChartSeriesFormula(selectedFormulaTarget.chartId, selectedFormulaTarget.seriesIndex, formula);
    }

    if (readOnly || !activeCell || getPivotTableAtCell(activeCell)) {
      return false;
    }

    setCellFormula(activeCell, formula);
    return true;
  }, [readOnly, getPivotTableAtCell, activeCell, selectedFormulaTarget, setCellFormula, setChartSeriesFormula]);

  const setSelectedCellStyle = React.useCallback((style: XlsxCellStyleInput) => {
    if (!activeCell) {
      return;
    }

    setCellStyle(activeCell, style);
  }, [activeCell, setCellStyle]);

  const setRangeStyle = React.useCallback((range: XlsxCellRange | readonly XlsxCellRange[], style: XlsxCellStyleInput) => {
    const worksheet = getActiveWorksheet();
    if (readOnly || !worksheet || !workbook) {
      return;
    }

    const areas = "start" in range ? [normalizeRange(range)] : range.map(normalizeRange);
    const beforeStates: Array<{ before: CellMutationState; cell: XlsxCellAddress }> = [];
    for (const area of areas) {
      for (let row = area.start.row; row <= area.end.row; row += 1) {
        for (let col = area.start.col; col <= area.end.col; col += 1) {
          const cell = { row, col };
          const before = captureCellMutationState(cell);
          if (!before) {
            continue;
          }
          beforeStates.push({
            before,
            cell
          });
        }
      }
    }

    if (beforeStates.length === 0) {
      return;
    }

    for (const area of areas) worksheet.setRangeStyle(rangeToA1(area), style);
    const mutations: RangeCellMutation[] = [];
    for (const mutation of beforeStates) {
      const after = captureCellMutationState(mutation.cell);
      if (!after) {
        continue;
      }
      mutations.push({
        after,
        before: mutation.before,
        cell: mutation.cell
      });
    }

    refreshWorkbookState(workbook);
    recordRangeEditHistory(mutations, selectionRanges, activeCell);
  }, [activeCell, captureCellMutationState, getActiveWorksheet, readOnly, recordRangeEditHistory, refreshWorkbookState, selectionRanges, workbook]);

  const fillSelection = React.useCallback((targetRange: XlsxCellRange) => {
    const worksheet = getActiveWorksheet();
    if (readOnly || !worksheet || !workbook || !selection || selectionRanges.length > 1) {
      return;
    }

    if (intersectsPivot(targetRange)) return;
    const sourceRange = normalizeRange(selection);
    const nextRange = normalizeRange(targetRange);
    const sourceHeight = sourceRange.end.row - sourceRange.start.row + 1;
    const sourceWidth = sourceRange.end.col - sourceRange.start.col + 1;

    if (sourceHeight <= 0 || sourceWidth <= 0) {
      return;
    }

    const mutations: RangeCellMutation[] = [];
    for (let row = nextRange.start.row; row <= nextRange.end.row; row += 1) {
      for (let col = nextRange.start.col; col <= nextRange.end.col; col += 1) {
        if (rangeContainsCell(sourceRange, { row, col })) {
          continue;
        }

        const targetCell = { row, col };
        const before = captureCellMutationState(targetCell);
        if (!before) {
          continue;
        }

        const sourceRow = sourceRange.start.row + ((row - nextRange.start.row) % sourceHeight);
        const sourceCol = sourceRange.start.col + ((col - nextRange.start.col) % sourceWidth);
        const sourceFormula = worksheet.getFormulaAt(sourceRow, sourceCol);
        const sourceStyle = cloneCellStyle(worksheet.getCellStyleAt(sourceRow, sourceCol));

        if (sourceFormula) {
          worksheet.setFormula(cellAddressToA1(targetCell), moveFormulaReferences(sourceFormula, { row: sourceRow, col: sourceCol }, targetCell));
        } else {
          const sourceValue = normalizeCellValue(worksheet.getCellAt(sourceRow, sourceCol).toJs());
          worksheet.setCell(cellAddressToA1(targetCell), sourceValue);
        }

        if (sourceStyle && typeof sourceStyle === "object") {
          worksheet.setCellStyleAt(targetCell.row, targetCell.col, sourceStyle);
        }

        const after = captureCellMutationState(targetCell);
        if (!after) {
          continue;
        }
        mutations.push({
          after,
          before,
          cell: targetCell
        });
      }
    }

    maybeRecalculateWorkbook(workbook);
    refreshWorkbookState(workbook);
    setSelection(nextRange);
    setActiveCell(nextRange.end);
    selectionAnchorRef.current = nextRange.start;
    recordRangeEditHistory(mutations, [nextRange], nextRange.end);
  }, [intersectsPivot, captureCellMutationState, getActiveWorksheet, maybeRecalculateWorkbook, readOnly, recordRangeEditHistory, refreshWorkbookState, selection, selectionRanges, workbook]);

  const mergeSelection = React.useCallback((mode: XlsxMergeMode = "cells") => {
    const worksheet = getActiveWorksheet();
    if (readOnly || !worksheet || !selection || selectionRanges.length > 1 || !workbook) {
      return;
    }

    if (intersectsPivot(selection)) return;

    const mergedRanges = resolveWorksheetMergeMetadata(worksheet).mergedRanges;
    const range = expandHighlightedRange(normalizeRange(selection), mergedRanges);
    const isSingleCell = range.start.row === range.end.row && range.start.col === range.end.col;
    if ((isSingleCell && mode !== "center") || (mode === "across" && range.start.col === range.end.col)) {
      return;
    }

    recordHistoryBeforeMutation();
    for (const merged of mergedRanges) {
      if (rangesIntersect(range, merged)) {
        worksheet.unmergeCells(rangeToA1(merged));
      }
    }
    if (mode === "across") {
      for (let row = range.start.row; row <= range.end.row; row += 1) {
        worksheet.mergeCells(rangeToA1({
          start: { row, col: range.start.col },
          end: { row, col: range.end.col }
        }));
      }
    } else {
      if (!isSingleCell) worksheet.mergeCells(rangeToA1(range));
      if (mode === "center") {
        worksheet.setCellStyleAt(range.start.row, range.start.col, { alignment: { horizontal: "center" } });
      }
    }
    refreshWorkbookState(workbook);
    selectionAnchorRef.current = range.start;
    setSelection(range);
    setActiveCell(range.start);
  }, [intersectsPivot, getActiveWorksheet, readOnly, recordHistoryBeforeMutation, refreshWorkbookState, selection, selectionRanges, workbook]);

  const unmergeSelection = React.useCallback(() => {
    const worksheet = getActiveWorksheet();
    if (readOnly || !worksheet || !selection || selectionRanges.length > 1 || !workbook) {
      return;
    }

    const range = normalizeRange(selection);
    if (intersectsPivot(selection)) return;

    const mergedRanges = resolveWorksheetMergeMetadata(worksheet).mergedRanges
      .filter((merged) => rangesIntersect(range, merged));
    if (mergedRanges.length === 0) return;

    recordHistoryBeforeMutation();
    for (const merged of mergedRanges) {
      worksheet.unmergeCells(rangeToA1(merged));
    }
    refreshWorkbookState(workbook);
  }, [intersectsPivot, getActiveWorksheet, readOnly, recordHistoryBeforeMutation, refreshWorkbookState, selection, selectionRanges, workbook]);

  const addSheet = React.useCallback((name?: string) => {
    if (readOnly || !workbook) {
      return;
    }

    recordHistoryBeforeMutation();
    const baseName = name?.trim() || "Sheet";
    let candidate = baseName;
    let counter = 2;
    while (workbook.sheetIndex(candidate) !== undefined) {
      candidate = `${baseName} ${counter}`;
      counter += 1;
    }

    workbook.addSheet(candidate);
    sheetOriginsRef.current = [...sheetOriginsRef.current, null];
    setFormControlsByWorkbookSheetIndex((current) => [...current, []]);
    setImagesByWorkbookSheetIndex((current) => [...current, []]);
    setShapesByWorkbookSheetIndex((current) => [...current, []]);
    if (imageAssetsRef.current) {
      imageAssetsRef.current.formControlsByWorkbookSheetIndex = [
        ...imageAssetsRef.current.formControlsByWorkbookSheetIndex,
        []
      ];
    }
    const nextSheets = buildSheetList(
      workbook,
      imageAssetsRef.current?.sheetStatesByWorkbookSheetIndex,
      imageAssetsRef.current?.themePalette,
      imageAssetsRef.current?.styleById,
      imageAssetsRef.current?.namedCellStyleByName,
      imageAssetsRef.current?.tableStyleByName,
      showHiddenSheets
    );
    setSheets(nextSheets);
    const nextChartAssets = imageAssetsRef.current
      ? loadWorkbookChartAssets(workbook, imageAssetsRef.current, buildVisibleSheetIndexMap(nextSheets), showHiddenSheets)
      : null;
    if (imageAssetsRef.current) {
      setChartAssets(nextChartAssets);
    }
    const nextIndex = nextSheets.findIndex((sheet) => sheet.name === candidate);
    setActiveSheetIndexState(nextIndex >= 0 ? nextIndex : 0);
    const nextTabIndex = nextChartAssets?.tabs.findIndex((tab) => tab.kind === "sheet" && tab.name === candidate) ?? -1;
    if (nextTabIndex >= 0) {
      setActiveTabIndexState(nextTabIndex);
    }
    advanceRevision(null);
  }, [readOnly, recordHistoryBeforeMutation, setChartAssets, workbook]);

  const removeActiveSheet = React.useCallback(() => {
    if (readOnly || !workbook || !activeSheet) {
      return;
    }

    recordHistoryBeforeMutation();
    workbook.removeSheet(activeSheet.workbookSheetIndex);
    setPivotTables(readPivotTables(workbook));
    sheetOriginsRef.current = sheetOriginsRef.current.filter((_, index) => index !== activeSheet.workbookSheetIndex);
    setFormControlsByWorkbookSheetIndex((current) => current.filter((_, index) => index !== activeSheet.workbookSheetIndex));
    setImagesByWorkbookSheetIndex((current) => current.filter((_, index) => index !== activeSheet.workbookSheetIndex));
    setShapesByWorkbookSheetIndex((current) => current.filter((_, index) => index !== activeSheet.workbookSheetIndex));
    if (imageAssetsRef.current) {
      imageAssetsRef.current.formControlsByWorkbookSheetIndex = imageAssetsRef.current.formControlsByWorkbookSheetIndex.filter(
        (_, index) => index !== activeSheet.workbookSheetIndex
      );
      imageAssetsRef.current.sheetStatesByWorkbookSheetIndex = imageAssetsRef.current.sheetStatesByWorkbookSheetIndex.filter(
        (_, index) => index !== activeSheet.workbookSheetIndex
      );
    }
    const nextSheets = buildSheetList(
      workbook,
      imageAssetsRef.current?.sheetStatesByWorkbookSheetIndex,
      imageAssetsRef.current?.themePalette,
      imageAssetsRef.current?.styleById,
      imageAssetsRef.current?.namedCellStyleByName,
      imageAssetsRef.current?.tableStyleByName,
      showHiddenSheets
    );
    setSheets(nextSheets);
    if (imageAssetsRef.current) {
      setChartAssets(loadWorkbookChartAssets(workbook, imageAssetsRef.current, buildVisibleSheetIndexMap(nextSheets), showHiddenSheets));
    }
    setActiveSheetIndexState((current) => Math.max(0, Math.min(current, nextSheets.length - 1)));
    advanceRevision(null);
  }, [activeSheet, readOnly, recordHistoryBeforeMutation, setChartAssets, workbook]);

  const defineNamedRange = React.useCallback((name: string, range?: XlsxCellRange | null) => {
    if (readOnly || !workbook) {
      return;
    }

    const trimmed = name.trim();
    if (!trimmed) {
      return;
    }

    const targetRange = range ?? (selectionRanges.length === 1 ? selection : null);
    if (!targetRange) {
      return;
    }

    recordHistoryBeforeMutation();
    workbook.defineName(trimmed, rangeToA1(targetRange));
    advanceRevision(null);
  }, [readOnly, recordHistoryBeforeMutation, selection, selectionRanges, workbook]);

  const pasteText = React.useCallback((text: string) => {
    const worksheet = getActiveWorksheet();
    const targetCell = activeCell ?? selection?.start ?? null;
    if (readOnly || !worksheet || !workbook || !targetCell || selectionRanges.length > 1 || !text) {
      return false;
    }

    const grid = parseClipboardText(text);
    if (grid.length === 0 || grid.every((row) => row.length === 0)) {
      return false;
    }

    if (intersectsPivot({ start: targetCell, end: { row: targetCell.row + grid.length - 1, col: targetCell.col + Math.max(...grid.map(row => row.length)) - 1 } })) return false;

    const mutations: RangeCellMutation[] = [];
    for (let rowIndex = 0; rowIndex < grid.length; rowIndex += 1) {
      const row = grid[rowIndex] ?? [];
      for (let colIndex = 0; colIndex < row.length; colIndex += 1) {
        const rawValue = row[colIndex] ?? "";
        const nextCell = {
          col: targetCell.col + colIndex,
          row: targetCell.row + rowIndex
        };
        const before = captureCellMutationState(nextCell);
        if (!before) {
          continue;
        }
        const textCell = isTextCell(worksheet, nextCell);
        const formula = textCell ? null : getUserEnteredFormula(rawValue, locale);
        if (formula) {
          worksheet.setFormula(cellAddressToA1(nextCell), normalizeFormulaReferences(formula));
          applyInputNumberFormat(worksheet, nextCell, formula);
          const after = captureCellMutationState(nextCell);
          if (!after) {
            continue;
          }
          mutations.push({
            after,
            before,
            cell: nextCell
          });
        } else {
          const nextValue = textCell ? rawValue : coerceUserEnteredValue(rawValue, locale, "paste");
          worksheet.setCell(cellAddressToA1(nextCell), nextValue);
          if (typeof nextValue === "number") applyInputNumberFormat(worksheet, nextCell, rawValue);
          const after = captureCellMutationState(nextCell);
          if (!after) {
            continue;
          }
          mutations.push({
            after,
            before,
            cell: nextCell
          });
        }
      }
    }

    maybeRecalculateWorkbook(workbook);
    refreshWorkbookState(workbook);
    const nextRange = normalizeRange({
      start: targetCell,
      end: {
        col: targetCell.col + Math.max(0, Math.max(...grid.map((row) => row.length), 1) - 1),
        row: targetCell.row + grid.length - 1
      }
    });
    setActiveCell(targetCell);
    setSelection(nextRange);
    selectionAnchorRef.current = targetCell;
    recordRangeEditHistory(mutations, [nextRange], targetCell);
    return true;
  }, [intersectsPivot, activeCell, captureCellMutationState, getActiveWorksheet, locale, maybeRecalculateWorkbook, readOnly, recordRangeEditHistory, refreshWorkbookState, selection, selectionRanges, workbook]);

  const pasteStructuredClipboardData = React.useCallback((serializedPayload: string) => {
    const worksheet = getActiveWorksheet();
    const targetCell = activeCell ?? selection?.start ?? null;
    if (readOnly || !worksheet || !workbook || !targetCell || selectionRanges.length > 1 || !serializedPayload) {
      return false;
    }

    let payload: ClipboardPayload;
    try {
      payload = JSON.parse(serializedPayload) as ClipboardPayload;
    } catch {
      return false;
    }

    if (!Array.isArray(payload.cells) || payload.cells.length === 0) {
      return false;
    }

    if (payload.cells.some(cell => intersectsPivot({
      start: { row: targetCell.row + cell.rowOffset, col: targetCell.col + cell.colOffset },
      end: { row: targetCell.row + cell.rowOffset, col: targetCell.col + cell.colOffset }
    })) || (Array.isArray(payload.merges) ? payload.merges : []).some(merge => intersectsPivot({
      start: { row: targetCell.row + merge.rowOffset, col: targetCell.col + merge.colOffset },
      end: { row: targetCell.row + merge.rowOffset + merge.rowSpan - 1, col: targetCell.col + merge.colOffset + merge.colSpan - 1 }
    }))) return false;

    const hasMergeOperations = Array.isArray(payload.merges) && payload.merges.some((merge) => (merge.rowSpan ?? 1) > 1 || (merge.colSpan ?? 1) > 1);
    const mutations: RangeCellMutation[] = [];
    if (hasMergeOperations) {
      recordHistoryBeforeMutation();
    }
    for (const cell of payload.cells) {
      const nextCell = {
        col: targetCell.col + cell.colOffset,
        row: targetCell.row + cell.rowOffset
      };
      const before = hasMergeOperations ? null : captureCellMutationState(nextCell);
      const pasted = readPayloadCell(cell);

      if (cell.formula) {
        worksheet.setFormula(cellAddressToA1(nextCell), pastedFormula({ ...cell, formula: cell.formula }, nextCell));
        if (pasted.numberFormat !== undefined) {
          setNumberFormatAt(worksheet, nextCell.row, nextCell.col, pasted.numberFormat);
        }
        if (before) {
          const after = captureCellMutationState(nextCell);
          if (!after) {
            continue;
          }
          mutations.push({
            after,
            before,
            cell: nextCell
          });
        }
      } else {
        worksheet.setCell(cellAddressToA1(nextCell), pasted.value);
        if (pasted.numberFormat !== undefined) {
          setNumberFormatAt(worksheet, nextCell.row, nextCell.col, pasted.numberFormat);
        }
        if (before) {
          const after = captureCellMutationState(nextCell);
          if (!after) {
            continue;
          }
          mutations.push({
            after,
            before,
            cell: nextCell
          });
        }
      }
    }

    if (Array.isArray(payload.merges)) {
      for (const merge of payload.merges) {
        if ((merge.rowSpan ?? 1) <= 1 && (merge.colSpan ?? 1) <= 1) {
          continue;
        }

        const mergeRange = normalizeRange({
          start: {
            col: targetCell.col + merge.colOffset,
            row: targetCell.row + merge.rowOffset
          },
          end: {
            col: targetCell.col + merge.colOffset + merge.colSpan - 1,
            row: targetCell.row + merge.rowOffset + merge.rowSpan - 1
          }
        });
        worksheet.mergeCells(rangeToA1(mergeRange));
      }
    }

    maybeRecalculateWorkbook(workbook);
    refreshWorkbookState(workbook);
    const nextRange = normalizeRange({
      start: targetCell,
      end: {
        col: targetCell.col + Math.max((payload.cols ?? 1) - 1, 0),
        row: targetCell.row + Math.max((payload.rows ?? 1) - 1, 0)
      }
    });
    setActiveCell(targetCell);
    setSelection(nextRange);
    selectionAnchorRef.current = targetCell;
    if (!hasMergeOperations) {
      recordRangeEditHistory(mutations, [nextRange], targetCell);
    }
    return true;
  }, [
    intersectsPivot,
    activeCell,
    captureCellMutationState,
    getActiveWorksheet,
    maybeRecalculateWorkbook,
    readOnly,
    recordHistoryBeforeMutation,
    recordRangeEditHistory,
    refreshWorkbookState,
    selection,
    selectionRanges,
    workbook
  ]);

  const copySelectionToClipboard = React.useCallback(async (options?: XlsxCopyOptions) => {
    if (typeof navigator === "undefined" || !navigator.clipboard) {
      return false;
    }

    if (isWorkerBacked && activeSheet) {
      const bands = getCopiedBands();
      if (!bands) return false;
      const formatCell = options?.formatCell ?? formatCopiedCellRef.current;
      const textPromise = (async () => {
        const lines: string[] = [];
        const copiedCols = new Set<number>();
        for (const { index } of bandIndices(bands.cols)) copiedCols.add(index);
        for (const band of bands.rows) {
          for (let startRow = band.start; startRow <= band.end; startRow += 128) {
            const count = Math.min(128, band.end - startRow + 1);
            const batch = await getRowsBatchAsync(activeSheet.workbookSheetIndex, startRow, count);
            if (!batch) throw new Error("Unable to read the selected cells.");
            const values = new Map<string, string>();
            for (const entry of batch as Array<{ index: number; cells?: Array<{ col: number; value?: unknown; formula?: string; generalAlignment?: unknown; isMergedSecondary?: boolean; numericValue?: unknown; style?: unknown }> }>) {
              for (const cell of entry.cells ?? []) {
                if (!copiedCols.has(cell.col)) continue;
                if (cell.isMergedSecondary) {
                  values.set(`${entry.index}:${cell.col}`, "");
                  continue;
                }
                const value = String(cell.value ?? "");
                const cached = cell.formula ? activeSheet.cachedFormulaValues[cellAddressToA1({ row: entry.index, col: cell.col })] : undefined;
                const formatted = decodeHtmlEntities(cached !== undefined && value.startsWith("#") ? cached : value);
                const style = cell.style ?? resolveInheritedCellStyle(activeSheet, entry.index, cell.col);
                const copiedCell = {
                  col: cell.col,
                  formatted,
                  formula: cell.formula || null,
                  raw: workerRowRawValue(cell, formatted),
                  row: entry.index
                };
                const shown = displayedCellText(formatDisplayedCell, copiedCell, style, activeSheet);
                values.set(`${entry.index}:${cell.col}`, copiedCellText(formatCell, { ...copiedCell, formatted: shown }, style));
              }
            }
            for (let row = startRow; row < startRow + count; row++) {
              const cells: string[] = [];
              for (const { index: col } of bandIndices(bands.cols)) {
                // Rows carry only cells with content; the formatter still sees the empty ones, as it does in an editable workbook.
                cells.push(quoteClipboardField(values.get(`${row}:${col}`) ??
                  (formatCell ? copiedCellText(formatCell, { col, formatted: "", formula: null, raw: null, row }, null) : "")));
              }
              lines.push(cells.join("\t"));
            }
          }
        }
        return lines.join("\n");
      })();
      if (typeof ClipboardItem === "function" && navigator.clipboard.write) {
        await navigator.clipboard.write([new ClipboardItem({
          "text/plain": textPromise.then((text) => new Blob([text], { type: "text/plain" }))
        })]);
      } else {
        await navigator.clipboard.writeText(await textPromise);
      }
      return true;
    }

    const clipboardData = getClipboardData(options);
    if (!clipboardData) return false;

    if (typeof ClipboardItem === "function" && navigator.clipboard.write) {
      const customType = `web ${INTERNAL_CLIPBOARD_MIME}`;
      try {
        await navigator.clipboard.write([new ClipboardItem({
          [customType]: new Blob([clipboardData.structured], { type: INTERNAL_CLIPBOARD_MIME }),
          "text/html": new Blob([clipboardData.html], { type: "text/html" }),
          "text/plain": new Blob([clipboardData.text], { type: "text/plain" })
        })]);
        return true;
      } catch (error) {
        if (!(error instanceof TypeError) &&
          (!(error instanceof DOMException) || (error.name !== "NotAllowedError" && error.name !== "NotSupportedError"))) {
          throw error;
        }
        await navigator.clipboard.write([new ClipboardItem({
          "text/html": new Blob([clipboardData.html], { type: "text/html" }),
          "text/plain": new Blob([clipboardData.text], { type: "text/plain" })
        })]);
        return true;
      }
    }

    await navigator.clipboard.writeText(clipboardData.text);
    return true;
  }, [activeSheet, formatDisplayedCell, getClipboardData, getCopiedBands, getRowsBatchAsync, isWorkerBacked]);

  const pasteFromClipboard = React.useCallback<XlsxViewerController["pasteFromClipboard"]>(async (clipboardData) => {
    if (readOnly) return false;
    const state = drawingMutationState.current;
    const generation = loadGenerationRef.current;
    const data = await readBrowserClipboard(clipboardData);
    const latest = drawingMutationState.current;
    if (generation !== loadGenerationRef.current || latest.workbook !== state.workbook || latest.revision !== state.revision || latest.readOnly
      || latest.activeSheetIndex !== state.activeSheetIndex || latest.activeCell?.row !== state.activeCell?.row || latest.activeCell?.col !== state.activeCell?.col) return false;
    if (data.drawing) return pasteDrawing(data.drawing);
    if (data.structured && pasteStructuredClipboardData(data.structured)) return true;
    return Boolean(data.text) && pasteText(data.text!);
  }, [pasteDrawing, pasteStructuredClipboardData, pasteText, readOnly]);

  const undo = React.useCallback(() => {
    if (readOnly || !workbook || undoStackRef.current.length === 0) {
      return;
    }

    const entry = undoStackRef.current.pop();
    if (!entry) {
      return;
    }

    if (entry.kind === "cell-edit") {
      pushHistoryEntry(redoStackRef.current, entry);
      setHistoryRevision((current) => current + 1);
      applyCellEditHistoryEntry(entry, "undo");
      return;
    }

    if (entry.kind === "range-edit") {
      pushHistoryEntry(redoStackRef.current, entry);
      setHistoryRevision((current) => current + 1);
      applyRangeEditHistoryEntry(entry, "undo");
      return;
    }

    const currentSnapshot = createHistoryEntry();
    if (currentSnapshot) {
      currentSnapshot.turnId = entry.turnId;
      currentSnapshot.checkpoint = entry.checkpoint;
      pushHistoryEntry(redoStackRef.current, currentSnapshot);
    }
    setHistoryRevision((current) => current + 1);
    void restoreHistoryEntry(entry);
  }, [applyCellEditHistoryEntry, applyRangeEditHistoryEntry, createHistoryEntry, readOnly, restoreHistoryEntry, workbook]);

  const redo = React.useCallback(() => {
    if (readOnly || !workbook || redoStackRef.current.length === 0) {
      return;
    }

    const entry = redoStackRef.current.pop();
    if (!entry) {
      return;
    }

    if (entry.kind === "cell-edit") {
      pushHistoryEntry(undoStackRef.current, entry);
      setHistoryRevision((current) => current + 1);
      applyCellEditHistoryEntry(entry, "redo");
      return;
    }

    if (entry.kind === "range-edit") {
      pushHistoryEntry(undoStackRef.current, entry);
      setHistoryRevision((current) => current + 1);
      applyRangeEditHistoryEntry(entry, "redo");
      return;
    }

    const currentSnapshot = createHistoryEntry();
    if (currentSnapshot) {
      currentSnapshot.turnId = entry.turnId;
      currentSnapshot.checkpoint = entry.checkpoint;
      pushHistoryEntry(undoStackRef.current, currentSnapshot);
    }
    setHistoryRevision((current) => current + 1);
    void restoreHistoryEntry(entry);
  }, [applyCellEditHistoryEntry, applyRangeEditHistoryEntry, createHistoryEntry, readOnly, restoreHistoryEntry, workbook]);

  return React.useMemo(
    () => ({
      activeCell,
      activeCellAddress,
      activeSheet,
      activeSheetIndex,
      activeTab,
      activeTabIndex,
      addFormControl,
      addSheet,
      canRedo,
      canDownload: Boolean(file ?? src),
      canExport: Boolean(workbook),
      canLoadDeferred,
      canResize,
      canUndo,
      undoTurnId,
      redoTurnId,
      subscribeToRevision,
      revealCell,
      revealRange,
      canZoomIn,
      canZoomOut,
      charts,
      chartsheets,
      clearSelectedChart,
      clearSelectedChartElement,
      clearSelectedCells,
      clearSelectedImage,
      clearSelection,
      clearHighlightedRanges,
      highlightRanges,
      highlightedRanges,
      continueDeferredLoad,
      copySelectionToClipboard,
      defaultZoomScale,
      deferredLoadFileSize,
      defineNamedRange,
      displayFileName,
      formatDisplayedCell,
      locale,
      messages,
      download,
      arrangeDrawing,
      pasteDrawingFromClipboard,
      changeChartType,
      exportCsv,
      exportXlsx,
      getXlsxBytes,
      renderChartAsync,
      error,
      fillSelection,
      formControls,
      getChartById,
      getChartSeriesFormula,
      getChartsheetById,
      getImageById,
      getSheetCharts,
      getSheetFormControls,
      getSheetImages,
      getSheetShapes,
      pivotTables,
      pivotFieldListVisible,
      setPivotFieldListVisible,
      getPivotSourceFields,
      getPivotTableAtCell,
      upsertPivotTable,
      refreshPivotTable,
      refreshAllPivotTables,
      removePivotTable,
      pivotDrillDown,
      showPivotDetails,
      createPivotChart,
      togglePivotGroup,
      file,
      getClipboardData,
      getCellDisplayValue,
      getCellFormula,
      getFormControlItems,
      getCellSnapshotAsync: isWorkerBacked ? getCellSnapshotAsync : undefined,
      getActiveWorksheet,
      getRowsBatchAsync: isWorkerBacked ? getRowsBatchAsync : undefined,
      getAutofitCellsAsync: isWorkerBacked ? getAutofitCellsAsync : undefined,
      images,
      isLoadDeferred,
      isLoading,
      isChartsLoading,
      isWorkerBacked,
      mergeSelection,
      maxZoomScale: MAX_ZOOM_SCALE,
      minZoomScale: MIN_ZOOM_SCALE,
      moveChartBy,
      moveImageBy,
      pasteFromClipboard,
      pasteStructuredClipboardData,
      pasteText,
      removeActiveSheet,
      removeFormControl,
      readOnly,
      recalculate,
      redo,
      resetZoom,
      revision,
      valueEdit,
      resizeChartBy,
      resizeImageBy,
      frozenPanes: activeSheet?.freezePanes ?? null,
      canChangeFreezePanes,
      canChangeVisibility,
      canFreezePanes,
      hideRows,
      unhideRows,
      hideColumns,
      unhideColumns,
      freezePanes,
      unfreezePanes,
      resizeColumn,
      resizeRow,
      setCellFormula,
      setCellStyle,
      applyCellEdits,
      workbookIdentity,
      transformWorkbook,
      setCellStyles,
      setCellValue,
      setRangeStyle,
      setSelectedFormula,
      setZoomScale,
      setChartRect,
      setChartSeriesFormula,
      setImageRect,
      selectedChart,
      selectedChartElement,
      selectedChartFormula,
      selectedChartId,
      selectedCellFormula,
      selectedFormula,
      selectedFormulaTarget,
      selectedImage,
      selectedImageId,
      selectedRangeAddress,
      selectedValue,
      selectCell,
      selectChart,
      selectChartElement,
      selectImage,
      selectRange,
      selectRanges,
      selectionRanges,
      selection,
      setActiveSheetIndex,
      setActiveTabIndex,
      setSelectedCellFormula,
      setSelectedCellStyle,
      setSelectedCellValue,
      sheets,
      shapes,
      src,
      sortState,
      sortTable,
      tabs,
      tables,
      undo,
      unmergeSelection,
      updateChart,
      updateFormControl,
      workbook,
      zoomIn,
      zoomOut,
      zoomScale
    }),
    [
      activeCell,
      activeCellAddress,
      activeSheet,
      activeSheetIndex,
      activeTab,
      activeTabIndex,
      addFormControl,
      addSheet,
      canLoadDeferred,
      canRedo,
      canResize,
      canUndo,
      undoTurnId,
      redoTurnId,
      subscribeToRevision,
      revealCell,
      revealRange,
      canZoomIn,
      canZoomOut,
      charts,
      chartsheets,
      clearSelectedChart,
      clearSelectedChartElement,
      clearSelectedCells,
      clearSelectedImage,
      continueDeferredLoad,
      clearHighlightedRanges,
      highlightRanges,
      highlightedRanges,
      copySelectionToClipboard,
      defaultZoomScale,
      deferredLoadFileSize,
      defineNamedRange,
      displayFileName,
      formatDisplayedCell,
      locale,
      messages,
      download,
      arrangeDrawing,
      pasteDrawingFromClipboard,
      changeChartType,
      error,
      exportCsv,
      exportXlsx,
      getXlsxBytes,
      renderChartAsync,
      file,
      fillSelection,
      formControls,
      getChartById,
      getChartSeriesFormula,
      getChartsheetById,
      getImageById,
      getSheetCharts,
      getSheetFormControls,
      getSheetImages,
      getSheetShapes,
      pivotTables,
      pivotFieldListVisible,
      setPivotFieldListVisible,
      getPivotSourceFields,
      getPivotTableAtCell,
      upsertPivotTable,
      refreshPivotTable,
      refreshAllPivotTables,
      removePivotTable,
      pivotDrillDown,
      showPivotDetails,
      createPivotChart,
      togglePivotGroup,
      getClipboardData,
      getCellDisplayValue,
      getCellFormula,
      getFormControlItems,
      getCellSnapshotAsync,
      getActiveWorksheet,
      historyRevision,
      formControls,
      images,
      isLoadDeferred,
      isLoading,
      isChartsLoading,
      isWorkerBacked,
      mergeSelection,
      resetZoom,
      moveChartBy,
      moveImageBy,
      pasteFromClipboard,
      pasteStructuredClipboardData,
      pasteText,
      removeActiveSheet,
      removeFormControl,
      readOnly,
      recalculate,
      redo,
      revision,
      valueEdit,
      resizeChartBy,
      resizeImageBy,
      canChangeFreezePanes,
      canChangeVisibility,
      canFreezePanes,
      hideRows,
      unhideRows,
      hideColumns,
      unhideColumns,
      freezePanes,
      unfreezePanes,
      resizeColumn,
      resizeRow,
      setCellFormula,
      setCellStyle,
      applyCellEdits,
      workbookIdentity,
      transformWorkbook,
      setCellStyles,
      setCellValue,
      setRangeStyle,
      setSelectedFormula,
      setZoomScale,
      setChartRect,
      setChartSeriesFormula,
      setImageRect,
      selectedChart,
      selectedChartElement,
      selectedChartFormula,
      selectedChartId,
      selectedCellFormula,
      selectedFormula,
      selectedFormulaTarget,
      selectedImage,
      selectedImageId,
      selectedRangeAddress,
      selectedValue,
      selectCell,
      selectChart,
      selectChartElement,
      selectImage,
      selectRange,
      selectRanges,
      selectionRanges,
      selection,
      setActiveSheetIndex,
      setActiveTabIndex,
      setSelectedCellFormula,
      setSelectedCellStyle,
      setSelectedCellValue,
      sheets,
      shapes,
      sortState,
      sortTable,
      src,
      getAutofitCellsAsync,
      getRowsBatchAsync,
      tabs,
      tables,
      undo,
      unmergeSelection,
      updateChart,
      updateFormControl,
      workbook,
      zoomIn,
      zoomOut,
      zoomScale
    ]
  );
}
