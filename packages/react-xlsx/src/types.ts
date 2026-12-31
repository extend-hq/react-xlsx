import type { OfficeCharts } from "./office-chart-types";
import type * as React from "react";
import type { XlsxViewerMessages } from "./messages";
import type { Workbook, Worksheet } from "./duke-sheets/generated/duke_sheets_wasm.js";
import type { XlsxViewerPivots } from "./pivot-types";
import type { XlsxPivotTableEditor, XlsxPivotTableControlsRenderProps } from "./pivot-editor";
import type { XlsxPivotTableHeaderMenuRenderProps } from "./pivot-header-controls";

export type * from "./pivot-types";

export type { XlsxViewerMessages } from "./messages";

export interface XlsxThemePalette {
  colorsByIndex: Record<number, string>;
  majorLatinFont?: string;
  minorLatinFont?: string;
}

export interface XlsxResolvedCellStyle {
  [key: string]: unknown;
  alignment?: Record<string, unknown>;
  border?: Record<string, Record<string, unknown>>;
  cellControl?: {
    kind: "checkbox";
  };
  fill?: Record<string, unknown>;
  font?: Record<string, unknown>;
  tableStyleOverrides?: XlsxResolvedCellStyle;
}

export interface XlsxTableStyleDefinition {
  [elementType: string]: XlsxResolvedCellStyle;
}

export interface XlsxConditionalFormatValueObject {
  type: string;
  value?: number;
}

export interface XlsxConditionalDataBarRule {
  axisColor?: Record<string, unknown>;
  border?: boolean;
  color?: Record<string, unknown>;
  borderColor?: Record<string, unknown>;
  cfvos: XlsxConditionalFormatValueObject[];
  gradient?: boolean;
  kind: "dataBar";
  maxLength?: number;
  minLength?: number;
  negativeBarBorderColorSameAsPositive?: boolean;
  negativeBorderColor?: Record<string, unknown>;
  negativeFillColor?: Record<string, unknown>;
  priority: number;
  ranges: XlsxCellRange[];
  showValue?: boolean;
}

export interface XlsxConditionalColorScaleRule {
  cfvos: XlsxConditionalFormatValueObject[];
  colors: Record<string, unknown>[];
  kind: "colorScale";
  priority: number;
  ranges: XlsxCellRange[];
}

export interface XlsxConditionalFormatIcon {
  iconId: number;
  iconSet: string;
}

export interface XlsxConditionalIconSetRule {
  cfvos: XlsxConditionalFormatValueObject[];
  icons: XlsxConditionalFormatIcon[];
  kind: "iconSet";
  priority: number;
  ranges: XlsxCellRange[];
  reverse?: boolean;
  showValue?: boolean;
}

export interface XlsxConditionalStyledRule {
  aboveAverage?: boolean;
  bottom?: boolean;
  equalAverage?: boolean;
  formulas: string[];
  kind: "styled";
  operator?: string;
  percent?: boolean;
  priority: number;
  rank?: number;
  ranges: XlsxCellRange[];
  ruleType: string;
  stdDev?: number;
  stopIfTrue?: boolean;
  style: XlsxResolvedCellStyle;
  text?: string;
  timePeriod?: string;
}

export type XlsxConditionalFormatRule =
  | XlsxConditionalColorScaleRule
  | XlsxConditionalStyledRule
  | XlsxConditionalDataBarRule
  | XlsxConditionalIconSetRule;

export interface XlsxDataValidation {
  allowBlank?: boolean;
  errorMessage?: string;
  errorStyle?: string;
  inputMessage?: string;
  listSource?: string;
  ranges: XlsxCellRange[];
  showDropdown?: boolean;
  showErrorAlert?: boolean;
  showInputMessage?: boolean;
  validationType: string;
}

export interface XlsxFreezePanes {
  col: number;
  row: number;
}

export type XlsxSheetVisibility = "hidden" | "veryHidden" | "visible";

export interface XlsxOfficeLayout {
  columnDigitWidthPt?: number;
  defaultColumnPx: number;
  defaultRowPx: number;
  columns: Record<number, { sourcePx: number; sizePx: number }>;
  rows: Record<number, { sourcePx: number; sizePx: number }>;
}

export interface XlsxSheetData {
  officeLayout?: XlsxOfficeLayout;
  cellStyleIds?: Record<string, number>;
  autoFilterRanges: XlsxCellRange[];
  cachedFormulaValues: Record<string, string>;
  colWidthOverridesPx: Record<number, number>;
  colStyleIds: Record<number, number>;
  hiddenCols?: number[];
  hiddenRows?: number[];
  conditionalFormatRules: XlsxConditionalFormatRule[];
  dataValidations: XlsxDataValidation[];
  name: string;
  visibility: XlsxSheetVisibility;
  columnWidthCharacterWidthPx?: number;
  defaultColWidthPx: number;
  defaultRowHeightPx: number;
  freezePanes: XlsxFreezePanes | null;
  hasHorizontalMerges: boolean;
  hasVerticalMerges: boolean;
  maxHorizontalMergeEndCol: number;
  maxVerticalMergeEndRow: number;
  mergedRanges?: XlsxCellRange[];
  minUsedCol: number;
  minUsedRow: number;
  maxUsedCol: number;
  maxUsedRow: number;
  rowCount: number;
  colCount: number;
  rowHeightOverridesPx: Record<number, number>;
  rowStyleIds: Record<number, number>;
  namedCellStyleByName: Record<string, XlsxResolvedCellStyle>;
  styleById: Record<number, XlsxResolvedCellStyle>;
  tableStyleByName: Record<string, XlsxTableStyleDefinition>;
  visibleRows: number[];
  visibleCols: number[];
  colWidths: number[];
  rowHeights: number[];
  showGridLines: boolean;
  sparklines: XlsxSparkline[];
  themePalette: XlsxThemePalette;
  workbookSheetIndex: number;
  zoomScale?: number;
}

export interface XlsxCellAddress {
  col: number;
  row: number;
}

export interface XlsxCellRange {
  end: XlsxCellAddress;
  start: XlsxCellAddress;
}

export type XlsxMergeMode = "cells" | "center" | "across";

export interface XlsxParsedRange {
  kind: "cells" | "rows" | "columns";
  range: XlsxCellRange;
  sheetName: string | null;
}

export interface XlsxHighlightRangeOptions {
  /** Navigates to the worksheet and reveals the first range. Defaults to true. */
  autoScroll?: boolean;
  /** Visible worksheet index for an unqualified reference. Defaults to the active worksheet. */
  sheetIndex?: number;
}

export interface XlsxRangeHighlight extends XlsxParsedRange {
  /** Whether this entry is the navigation target for the current highlight update. */
  autoScroll: boolean;
  sheetName: string;
  workbookSheetIndex: number;
}

/**
 * Color value accepted by persisted workbook style mutation APIs.
 *
 * Use `rgb` with a six-character `hex` value such as `"2563EB"` for the
 * simplest browser-to-Excel mapping. `argb`, `theme`, and `indexed` are
 * available for callers that need to preserve Excel-native color references.
 */
export interface XlsxCellStyleColorInput {
  /** Excel color representation to write. Defaults are handled by the workbook engine. */
  colorType?: "auto" | "rgb" | "argb" | "theme" | "indexed";
  /** Hex color string, for example `"2563EB"` for RGB or `"FF2563EB"` for ARGB. */
  hex?: string;
  /** Red channel, 0-255. */
  r?: number;
  /** Green channel, 0-255. */
  g?: number;
  /** Blue channel, 0-255. */
  b?: number;
  /** Alpha channel, 0-255, used by ARGB colors. */
  a?: number;
  /** Theme color index for Excel theme colors. */
  themeIndex?: number;
  /** Theme tint/shade adjustment. */
  tint?: number;
  /** Indexed color palette entry. */
  paletteIndex?: number;
}

/** Font styling to persist on a cell or range. */
export interface XlsxCellFontStyleInput {
  /** Font face name, such as `"Aptos"` or `"Calibri"`. */
  name?: string;
  /** Font size in points. */
  size?: number;
  /** Whether the font is bold. */
  bold?: boolean;
  /** Whether the font is italic. */
  italic?: boolean;
  /** Underline style. */
  underline?: "none" | "single" | "double" | "singleAccounting" | "doubleAccounting";
  /** Whether the font is struck through. */
  strikethrough?: boolean;
  /** Font color. */
  color?: XlsxCellStyleColorInput;
  /** Baseline, superscript, or subscript positioning. */
  verticalAlign?: "baseline" | "superscript" | "subscript";
  /** Excel font family classification. */
  family?: number;
  /** Font charset identifier. */
  charset?: number;
  /** Excel font scheme value. */
  scheme?: string;
}

/** A color stop used by gradient fills. */
export interface XlsxCellGradientStopInput {
  /** Stop position from 0 to 1. */
  position: number;
  /** Stop color. */
  color: XlsxCellStyleColorInput;
}

/** Fill styling to persist on a cell or range. */
export interface XlsxCellFillStyleInput {
  /** Fill type. Use `"solid"` with `color` for typical Excel fill color. */
  fillType?: "none" | "solid" | "pattern" | "gradient";
  /** Primary fill color. */
  color?: XlsxCellStyleColorInput;
  /** Excel pattern name for pattern fills. */
  pattern?: string;
  /** Foreground color for pattern fills. */
  foreground?: XlsxCellStyleColorInput;
  /** Background color for pattern fills. */
  background?: XlsxCellStyleColorInput;
  /** Gradient type for gradient fills. */
  gradientType?: "linear" | "path";
  /** Gradient angle in degrees. */
  angle?: number;
  /** Gradient color stops. */
  stops?: XlsxCellGradientStopInput[];
}

/** A single border edge style. */
export interface XlsxCellBorderEdgeInput {
  /** Excel border line style. */
  style?: "none" | "thin" | "medium" | "thick" | "dashed" | "dotted" | "double" | "hair" | "mediumDashed" | "dashDot" | "mediumDashDot" | "dashDotDot" | "mediumDashDotDot" | "slantDashDot";
  /** Border line color. */
  color?: XlsxCellStyleColorInput;
}

/** Border styling to persist on a cell or range. */
export interface XlsxCellBorderStyleInput {
  /** Left border edge. */
  left?: XlsxCellBorderEdgeInput;
  /** Right border edge. */
  right?: XlsxCellBorderEdgeInput;
  /** Top border edge. */
  top?: XlsxCellBorderEdgeInput;
  /** Bottom border edge. */
  bottom?: XlsxCellBorderEdgeInput;
  /** Diagonal border edge. */
  diagonal?: XlsxCellBorderEdgeInput;
  /** Diagonal border direction. */
  diagonalDirection?: "none" | "down" | "up" | "both";
}

/** Alignment styling to persist on a cell or range. */
export interface XlsxCellAlignmentInput {
  /** Horizontal alignment. */
  horizontal?: "general" | "left" | "center" | "right" | "fill" | "justify" | "centerContinuous" | "distributed";
  /** Vertical alignment. */
  vertical?: "top" | "center" | "bottom" | "justify" | "distributed";
  /** Whether text wraps inside the cell. */
  wrapText?: boolean;
  /** Whether text shrinks to fit the cell. */
  shrinkToFit?: boolean;
  /** Indentation level. */
  indent?: number;
  /** Text rotation in degrees. */
  rotation?: number;
  /** Text reading order. */
  readingOrder?: "contextDependent" | "leftToRight" | "rightToLeft";
}

/** Number format styling to persist on a cell or range. */
export interface XlsxCellNumberFormatInput {
  /** Number format source. Use `"custom"` with `formatString` for custom Excel formats. */
  formatType?: "general" | "builtin" | "custom";
  /** Built-in Excel number format id. */
  id?: number;
  /** Excel number format string, for example `"$#,##0.00"` or `"m/d/yyyy"`. */
  formatString?: string;
}

/** Protection flags to persist on a cell or range. */
export interface XlsxCellProtectionInput {
  /** Whether the cell is locked when sheet protection is enabled. */
  locked?: boolean;
  /** Whether the cell formula is hidden when sheet protection is enabled. */
  hidden?: boolean;
}

/**
 * Persisted Excel cell style patch.
 *
 * Passing a partial style updates the supplied style groups on the target cell
 * or range. Unlike the `getCellStyle` render override prop, this mutates the
 * workbook and is included in exported XLSX bytes.
 */
export interface XlsxCellStyleInput {
  /** Font formatting such as bold, italic, size, family, and font color. */
  font?: XlsxCellFontStyleInput;
  /** Cell fill formatting such as background color or gradient fill. */
  fill?: XlsxCellFillStyleInput;
  /** Border formatting for cell edges. */
  border?: XlsxCellBorderStyleInput;
  /** Alignment, wrapping, indentation, rotation, and reading order. */
  alignment?: XlsxCellAlignmentInput;
  /** Excel number/date/currency/percent format metadata. */
  numberFormat?: XlsxCellNumberFormatInput;
  /** Cell protection flags. */
  protection?: XlsxCellProtectionInput;
}

export interface XlsxSparkline {
  color?: string;
  firstColor?: string;
  highColor?: string;
  lastColor?: string;
  lowColor?: string;
  markerColor?: string;
  markers?: boolean;
  negative?: boolean;
  negativeColor?: string;
  range: XlsxCellRange;
  sheetName?: string;
  target: XlsxCellAddress;
  type: "column" | "line" | "winLoss";
}

export interface XlsxClipboardData {
  html: string;
  structured: string;
  text: string;
}

/** One cell of a copied selection, as passed to a copy formatter. */
export interface XlsxCopiedCell {
  /** Zero-based column index. */
  col: number;
  /** The text the cell displays, which is what a copy uses by default. */
  formatted: string;
  /** The cell's formula, including the leading `=`, or null when it holds a plain value. */
  formula: string | null;
  /** Whether `raw` is a date or time serial number, such as `45296` for a cell that displays 1/5/2024. */
  isDate: boolean;
  /**
   * The stored value behind the displayed text: `1234.56789012345` for a cell that displays `1,234.57`.
   * A formula cell gives its calculated result, an error gives its text such as `"#DIV/0!"`, and an
   * empty cell gives null.
   */
  raw: string | number | boolean | null;
  /** Zero-based row index. */
  row: number;
}

/** Returns the text to copy for one cell. */
export type XlsxCopiedCellFormatter = (cell: XlsxCopiedCell) => string;

/** One cell as the grid is about to display it, as passed to `formatDisplayedCell`. */
export interface XlsxDisplayedCell extends XlsxCopiedCell {
  /** The cell's number format code, such as `"$#,##0.00"` or `"m/d/yyyy"`, or null for General. */
  numberFormat: string | null;
  /** Name of the worksheet the cell is on. */
  sheetName: string;
  /** Index of the worksheet in the workbook, counting hidden sheets. */
  workbookSheetIndex: number;
}

/** Returns the text to show for one cell, or null or undefined to keep the text Excel would show. */
export type XlsxDisplayedCellFormatter = (cell: XlsxDisplayedCell) => string | null | undefined;

export interface XlsxCopyOptions {
  /** The cells are being cut: pasted within the viewer, their formulas keep their references, as in Excel. */
  cut?: boolean;
  /** Formats the copied cells for this copy only, in place of the controller's `formatCopiedCell`. */
  formatCell?: XlsxCopiedCellFormatter;
}

export interface XlsxTableColumn {
  id: number;
  index: number;
  name: string;
}

export interface XlsxTableStyleInfo {
  name?: string;
  showColumnStripes?: boolean;
  showFirstColumn?: boolean;
  showLastColumn?: boolean;
  showRowStripes?: boolean;
}

export interface XlsxTable {
  columns: XlsxTableColumn[];
  displayName: string;
  end: XlsxCellAddress;
  headerRowCount: number;
  headerRowCellStyle?: string;
  name: string;
  reference: string;
  start: XlsxCellAddress;
  styleInfo?: XlsxTableStyleInfo;
  totalsRowCount: number;
  totalsRowShown: boolean;
}

export type XlsxTableSortDirection = "ascending" | "descending";

export interface XlsxTableSortState {
  columnIndex: number;
  direction: XlsxTableSortDirection;
  tableName: string;
}

export interface XlsxImageMarker {
  col: number;
  colOffsetEmu: number;
  row: number;
  rowOffsetEmu: number;
}

export type XlsxImageAnchor =
  | {
      from: XlsxImageMarker;
      kind: "one-cell";
      sizeEmu: {
        cx: number;
        cy: number;
      };
    }
  | {
      kind: "absolute";
      positionEmu: {
        x: number;
        y: number;
      };
      sizeEmu: {
        cx: number;
        cy: number;
      };
    }
  | {
      from: XlsxImageMarker;
      kind: "two-cell";
      to: XlsxImageMarker;
    };

export interface XlsxImage {
  anchor: XlsxImageAnchor;
  description?: string;
  editable?: boolean;
  hyperlink?: string;
  id: string;
  mediaPath?: string;
  mimeType: string;
  name?: string;
  pictureRenderStatus?: "rendered" | "unchanged" | "unsupported";
  paintBounds?: {
    xPx: number;
    yPx: number;
    widthPx: number;
    heightPx: number;
    layoutWidthPx: number;
    layoutHeightPx: number;
  };
  sheetIndex: number;
  src: string;
  workbookSheetIndex: number;
  zIndex: number;
}

export interface XlsxShapeFill {
  color?: string;
  none?: boolean;
  opacity?: number;
}

export interface XlsxShapeStroke {
  color?: string;
  dash?: string;
  headEndType?: string;
  none?: boolean;
  opacity?: number;
  tailEndType?: string;
  widthPx?: number;
}

export interface XlsxShapeTextRun {
  bold?: boolean;
  color?: string;
  fontFamily?: string;
  fontSizePt?: number;
  italic?: boolean;
  text: string;
  underline?: boolean;
}

export interface XlsxShapeParagraph {
  align?: "center" | "justify" | "left" | "right";
  runs: XlsxShapeTextRun[];
}

export interface XlsxShapeTextBox {
  horizontalAlign?: "center" | "left";
  insetPx?: {
    bottom: number;
    left: number;
    right: number;
    top: number;
  };
  verticalAlign?: "bottom" | "middle" | "top";
}

export interface XlsxShape {
  anchor: XlsxImageAnchor;
  description?: string;
  fill?: XlsxShapeFill;
  flipH?: boolean;
  flipV?: boolean;
  geometry: string;
  geometryAdjustments?: Record<string, number>;
  hidden?: boolean;
  hyperlink?: string;
  id: string;
  name?: string;
  paragraphs: XlsxShapeParagraph[];
  rotationDeg?: number;
  scaleX?: number;
  scaleY?: number;
  sheetIndex: number;
  svgPath?: string;
  svgViewBox?: {
    height: number;
    width: number;
  };
  stroke?: XlsxShapeStroke;
  textBox?: XlsxShapeTextBox;
  workbookSheetIndex: number;
  zIndex: number;
}

export type XlsxFormControlKind =
  | "button"
  | "checkbox"
  | "dropdown"
  | "editbox"
  | "group-box"
  | "label"
  | "listbox"
  | "radio"
  | "scrollbar"
  | "spinner"
  | "unknown";

export type XlsxFormControlState = "unchecked" | "checked" | "mixed";

export type XlsxFormControlSelectionMode = "single" | "multi" | "extend";

export interface XlsxFormControlCaptionRun {
  font?: XlsxCellFontStyleInput;
  text: string;
}

export interface XlsxFormControlCaption {
  horizontalAlignment?: "general" | "left" | "center" | "right" | "fill" | "justify" | "centerContinuous" | "distributed";
  runs: XlsxFormControlCaptionRun[];
  verticalAlignment?: "top" | "center" | "bottom" | "justify" | "distributed";
}

export type XlsxFormControlCaptionInput = string | XlsxFormControlCaption;

export type XlsxFormControlKindInput =
  | { kind: "button"; caption: XlsxFormControlCaptionInput }
  | { kind: "checkbox"; caption: XlsxFormControlCaptionInput; state: XlsxFormControlState; cellLink?: string; no3D?: boolean }
  | { kind: "optionButton"; caption: XlsxFormControlCaptionInput; state: Exclude<XlsxFormControlState, "mixed">; cellLink?: string; no3D?: boolean }
  | { kind: "label"; caption: XlsxFormControlCaptionInput }
  | { kind: "groupBox"; caption: XlsxFormControlCaptionInput; no3D?: boolean }
  | { kind: "listBox"; inputRange?: string; cellLink?: string; selection: XlsxFormControlSelectionMode; selected?: number[]; no3D?: boolean }
  | { kind: "dropdown"; inputRange?: string; cellLink?: string; selected?: number; lines: number; no3D?: boolean }
  | { kind: "editbox"; caption: XlsxFormControlCaptionInput; legacyObjectType?: number; rawObj?: Uint8Array | number[]; rawProperties?: Array<[string, string]> }
  | { kind: "scrollbar"; value: number; min: number; max: number; increment: number; page: number; horizontal?: boolean; cellLink?: string }
  | { kind: "spinner"; value: number; min: number; max: number; increment: number; cellLink?: string }
  | { kind: "unknown"; objectType: string; legacyObjectType?: number; caption?: XlsxFormControlCaptionInput; rawObj?: Uint8Array | number[]; rawProperties?: Array<[string, string]> };

interface XlsxFormControlMetadataInput {
  altText?: string;
  hidden?: boolean;
  kind: XlsxFormControlKindInput;
  locked?: boolean;
  macroName?: string;
  name?: string;
  printable?: boolean;
  rawClientData?: Array<Uint8Array | number[]>;
  title?: string;
}

export type XlsxFormControlInput = XlsxFormControlMetadataInput & (
  | {
      anchor: Extract<XlsxImageAnchor, { kind: "two-cell" }>;
      editAs?: "twoCell" | "oneCell" | "absolute";
    }
  | {
      anchor: Exclude<XlsxImageAnchor, { kind: "two-cell" }>;
      editAs?: never;
    }
);

export type XlsxFormControlPatch = Partial<Omit<XlsxFormControlMetadataInput, "kind">> & {
  anchor?: XlsxImageAnchor;
  editAs?: "twoCell" | "oneCell" | "absolute";
  kind?: XlsxFormControlKindInput;
};

export interface XlsxFormControl {
  anchor: XlsxImageAnchor;
  altText?: string;
  /** Original rich caption reported by Duke Sheets. */
  caption?: XlsxFormControlCaption;
  checked?: boolean;
  /** Duke Sheets' stable zero-based index for this worksheet load. */
  controlIndex?: number;
  /** Original two-cell anchor behavior. */
  editAs?: "twoCell" | "oneCell" | "absolute";
  firstInGroup?: boolean;
  fontFamily?: string;
  fontSizePt?: number;
  hidden?: boolean;
  horizontal?: boolean;
  id: string;
  increment?: number;
  inputRange?: string;
  /** Current formatted labels resolved from a dropdown or list box input range. */
  items?: string[];
  kind: XlsxFormControlKind;
  label?: string;
  lines?: number;
  linkedCell?: string;
  locked?: boolean;
  macroName?: string;
  max?: number;
  min?: number;
  name?: string;
  no3D?: boolean;
  page?: number;
  printable?: boolean;
  objectType?: string;
  legacyObjectType?: number;
  rawClientData?: number[][];
  rawObj?: number[];
  rawProperties?: Array<[string, string]>;
  /** Zero-based selected item index or indexes, matching Duke Sheets. */
  selected?: number | number[];
  selection?: XlsxFormControlSelectionMode;
  sheetIndex: number;
  state?: XlsxFormControlState;
  textAlign?: "center" | "left" | "right";
  textColor?: string;
  title?: string;
  value?: number;
  workbookSheetIndex: number;
  zIndex: number;
}

export interface XlsxFormControlActionEvent {
  control: XlsxFormControl;
  type: "activate";
}

export interface XlsxFormControlChangeEvent {
  control: XlsxFormControl;
  previousControl: XlsxFormControl;
  type: "change";
}

export interface XlsxFormControlRenderProps {
  /** Activates a button control. No-ops in read-only mode. */
  activate: () => void;
  /** Current checked state for checkbox and radio controls. */
  checked: boolean;
  /** Full parsed control metadata. Switch on `control.kind` to render a kind-specific component. */
  control: XlsxFormControl;
  /** True when this control cannot be changed through the viewer. */
  disabled: boolean;
  /** Current formatted dropdown or list box items resolved from the control input range. */
  items: string[];
  /** Display label after placeholder Excel names have been removed. */
  label: string;
  /** True when a checkbox is in Excel's indeterminate state. */
  mixed: boolean;
  /** True when the viewer is rendering without workbook mutation support. */
  readOnly: boolean;
  /** Calculated worksheet-relative control rectangle in CSS pixels. */
  rect: XlsxImageRect;
  /** Persists a dropdown or list box selection. No-ops for other control kinds or in read-only mode. */
  setSelected: (selected: number | number[] | undefined) => boolean;
  /** Persists a checkbox or radio state. No-ops for other control kinds or in read-only mode. */
  setState: (state: XlsxFormControlState) => boolean;
  /** Persists a scrollbar or spinner value. No-ops for other control kinds or in read-only mode. */
  setValue: (value: number) => boolean;
  /** Stops an event from leaking into worksheet selection. */
  stopPropagation: (event: React.SyntheticEvent) => void;
  /** Apply this style to the custom control root to preserve worksheet positioning and sizing. */
  style: React.CSSProperties;
  /** Current worksheet zoom multiplier, where `1` is 100%. */
  zoomFactor: number;
}

export interface XlsxChartReference {
  formula?: string;
  refType?: string;
  values?: Array<number | string | null>;
}

export interface XlsxChartDataLabels {
  pointLabels?: XlsxChartPointDataLabel[];
  raw?: Record<string, unknown>;
  showBubbleSize?: boolean;
  showCategoryName?: boolean;
  showLegendKey?: boolean;
  showPercent?: boolean;
  showSeriesName?: boolean;
  showValue?: boolean;
}

export interface XlsxChartPointDataLabel {
  deleted?: boolean;
  fontSizePt?: number;
  index: number;
  showBubbleSize?: boolean;
  showCategoryName?: boolean;
  showPercent?: boolean;
  showSeriesName?: boolean;
  showValue?: boolean;
  x?: number;
  y?: number;
}

export interface XlsxChartLegend {
  overlay?: boolean;
  position?: string;
  raw?: Record<string, unknown>;
}

export interface XlsxChartAxis {
  crossId?: number;
  crosses?: string;
  crossBetween?: string;
  delete?: boolean;
  id?: number;
  labelPosition?: string;
  logBase?: number;
  orientation?: string;
  majorUnit?: number;
  max?: number;
  min?: number;
  majorGridlines?: boolean;
  majorGridlineColor?: string;
  majorTickMark?: string;
  minorUnit?: number;
  minorGridlines?: boolean;
  minorTickMark?: string;
  numberFormat?: {
    formatCode?: string;
    sourceLinked?: boolean;
  };
  position?: string;
  raw?: Record<string, unknown>;
  shapeProperties?: Record<string, unknown>;
  tickLabelSkip?: number;
  tickMarkSkip?: number;
}

export interface XlsxChartPointStyle {
  color?: string;
  explosion?: number;
  index: number;
  lineColor?: string;
}

export interface XlsxChartSeries {
  bubbleSizeRef?: XlsxChartReference | null;
  bubbleSizes?: Array<number | null>;
  categories: Array<number | string | null>;
  categoriesRef?: XlsxChartReference | null;
  color?: string;
  dataPoints: unknown[];
  dataPointStyles?: XlsxChartPointStyle[];
  formatIdx?: number;
  hidden?: boolean;
  id: string;
  invertIfNegative?: boolean;
  lineColor?: string;
  lineWidthPx?: number;
  marker?: Record<string, unknown>;
  markerColor?: string;
  markerLineColor?: string;
  markerSize?: number;
  markerSymbol?: string;
  name?: string;
  negativeColor?: string;
  negativeLineColor?: string;
  raw?: Record<string, unknown>;
  shapeProperties?: Record<string, unknown>;
  smooth?: boolean;
  values: Array<number | null>;
  valuesRef?: XlsxChartReference | null;
}

export type XlsxChartElementSelection =
  | { kind: "chart"; chartId: string }
  | { kind: "legend"; chartId: string }
  | { kind: "series"; chartId: string; seriesId: string; seriesIndex: number }
  | { kind: "point"; chartId: string; seriesId: string; seriesIndex: number; pointIndex: number }
  | { kind: "legendEntry"; chartId: string; seriesId: string; seriesIndex: number; legendIndex?: number };

export type XlsxFormulaTarget =
  | { kind: "cell"; cell: XlsxCellAddress | null }
  | { kind: "chartSeries"; chartId: string; seriesId: string; seriesIndex: number }
  | null;

export interface XlsxChartTypeGroup {
  axisIds?: number[];
  chartType: string;
  dataLabels?: XlsxChartDataLabels | null;
  gapWidth?: number;
  is3d?: boolean;
  overlap?: number;
  raw?: Record<string, unknown>;
  series: XlsxChartSeries[];
  varyColors?: boolean;
}

export interface XlsxChartWall {
  fillColor?: string;
  hidden?: boolean;
  lineColor?: string;
  thickness?: number;
}

export interface XlsxChartRenderSource {
  kind: string;
  images?: Record<string, string>;
  drawings?: Record<string, { xml: string; images?: Record<string, string> }>;
  seriesTypes?: string[];
  indexedXSeries?: boolean[];
  dateCategorySeries?: boolean[];
  sourceSeries?: XlsxChartSeries[];
  experimental?: boolean;
  xml: string;
  themeColors?: Record<string, string>;
  themeXml?: string;
  themeOverrideXml?: string;
  styleXml?: string;
  colorStyleXml?: string;
}

export interface XlsxChart {
  /** Original chart appearance used with the current workbook values during rendering. */
  renderSource?: XlsxChartRenderSource;
  anchor: XlsxImageAnchor;
  autoTitleDeleted?: boolean;
  axes: XlsxChartAxis[];
  axisLabelColor?: string;
  axisLineColor?: string;
  categoryAxis?: XlsxChartAxis | null;
  chartExLayout?: string;
  chartAreaBorderColor?: string;
  chartAreaFillColor?: string;
  chartColorPalette?: string[];
  chartColorPaletteOffset?: number;
  chartPath?: string;
  chartStyleId?: number;
  chartType: string;
  dataLabels?: XlsxChartDataLabels | null;
  displayBlanksAs?: string;
  editable?: boolean;
  firstSliceAngle?: number;
  fontFamily?: string;
  gapWidth?: number;
  holeSize?: number;
  id: string;
  is3d?: boolean;
  legend?: XlsxChartLegend | null;
  name?: string;
  overlap?: number;
  plotVisibleOnly?: boolean;
  raw?: Record<string, unknown>;
  radarStyle?: string;
  scatterStyle?: string;
  roundedCorners?: boolean;
  shape3d?: string;
  seriesAxis?: XlsxChartAxis | null;
  series: XlsxChartSeries[];
  sheetIndex: number;
  showDlblsOverMax?: boolean;
  sideWall?: XlsxChartWall | null;
  backWall?: XlsxChartWall | null;
  bubbleScale?: number;
  bubble3d?: boolean;
  floor?: XlsxChartWall | null;
  surfaceMaterial?: string;
  textColor?: string;
  title?: string;
  titleColor?: string;
  titleFontFamily?: string;
  typeGroups?: XlsxChartTypeGroup[];
  valueAxis?: XlsxChartAxis | null;
  varyColors?: boolean;
  view3d?: {
    depthPercent?: number;
    heightPercent?: number;
    perspective?: number;
    rAngAx?: boolean;
    rotX?: number;
    rotY?: number;
  };
  wireframe?: boolean;
  workbookSheetIndex: number;
  zIndex: number;
}

export interface XlsxChartsheet {
  chartIds: string[];
  chartPath?: string;
  id: string;
  index: number;
  name: string;
  raw?: Record<string, unknown>;
  workbookSheetIndex?: number;
}

export interface XlsxWorkbookTab {
  chartsheetIndex?: number;
  id: string;
  index: number;
  kind: "chartsheet" | "sheet";
  name: string;
  sheetIndex?: number;
  visibility?: XlsxSheetVisibility;
  workbookSheetIndex?: number;
}

export interface XlsxImageRect {
  height: number;
  left: number;
  top: number;
  width: number;
}

/** Rendered column widths and row heights in logical pixels, indexed by worksheet coordinates. */
export interface XlsxDrawingLayout {
  columnWidths: readonly number[];
  rowHeights: readonly number[];
}

export type XlsxImageResizeHandlePosition = "n" | "s" | "e" | "w" | "ne" | "nw" | "se" | "sw";

export interface XlsxImageRenderProps {
  /** The built-in image element that react-xlsx would render without customization. */
  defaultNode: React.ReactNode;
  /** Workbook image metadata, including source, anchor, name, alt text, and editability. */
  image: XlsxImage;
  /** The image rectangle in viewer pixels, including the current zoom level. */
  rect: XlsxImageRect;
  /** Absolute positioning styles to apply when rendering a replacement image node. */
  style: React.CSSProperties;
}

export interface XlsxImageSelectionRenderProps {
  /** The built-in selected-image outline and resize handles. */
  defaultNode: React.ReactNode;
  /** Returns pointer handlers and styles for a custom resize handle. */
  getHandleProps: (
    position: XlsxImageResizeHandlePosition
  ) => {
    onPointerDown: (event: React.PointerEvent<HTMLElement>) => void;
    style: React.CSSProperties;
  };
  /** The currently selected image. */
  image: XlsxImage;
  /** The selected image rectangle in viewer pixels, including the current zoom level. */
  rect: XlsxImageRect;
}

export interface XlsxChartLoadingRenderProps {
  /** The chart that is waiting for its renderer or data. */
  chart: XlsxChart;
  /** The built-in chart loading placeholder. */
  defaultNode: React.ReactNode;
  /** The chart rectangle in viewer pixels, including the current zoom level. */
  rect: XlsxImageRect;
  /** Identifies whether chart metadata, rendering code, or map geometry is loading. */
  stage?: "metadata" | "renderer" | "map";
}

export interface XlsxFileTooLargeRenderProps {
  /** The built-in file-too-large message. */
  defaultNode: React.ReactNode;
  /** File name displayed in the viewer UI. */
  displayFileName: string;
  /** Actual file size in bytes. */
  fileSizeBytes: number;
  /** Configured maximum file size in bytes. */
  maxFileSizeBytes: number;
}

export interface XlsxScrollerRenderProps {
  /** Workbook grid content that should be rendered inside the scrollable viewport. */
  children: React.ReactNode;
  /** Props that must be applied to the actual scrollable viewport element. */
  viewportProps: React.HTMLAttributes<HTMLDivElement> & {
    ref: React.Ref<HTMLDivElement>;
    style: React.CSSProperties;
    tabIndex: number;
  };
}

export interface UseXlsxViewerControllerOptions {
  /** BCP 47 locale for number formatting and built-in UI text. Defaults to en-US. */
  locale?: string;
  /** Partial overrides for localized UI text, including accessibility labels. */
  messages?: Partial<XlsxViewerMessages>;
  /**
   * Allows row and column resizing even while editing is disabled by `readOnly`.
   *
   * @default false
   */
  allowResizeInReadOnly?: boolean;
  /** Allow session-only freeze and unfreeze in read-only mode. Defaults to false. */
  allowFreezeInReadOnly?: boolean;
  /** Allow session-only hiding and unhiding of rows and columns in read-only mode. Defaults to false. */
  allowHideInReadOnly?: boolean;
  /**
   * Leaves hidden rows and columns out of copied cells, so a copy pastes only what the grid shows.
   * By default a copy includes hidden rows and columns, as Excel does.
   *
   * @default false
   */
  copyVisibleCellsOnly?: boolean;
  /**
   * Defers loading until `continueDeferredLoad()` is called when the file is larger than this byte threshold.
   * Set to `0` to parse immediately.
   *
   * @default 0
   * @example
   * ```tsx
   * useXlsxViewerController({ file, deferLoadingAboveBytes: 10 * 1024 * 1024 })
   * ```
   */
  deferLoadingAboveBytes?: number;
  /**
   * Local workbook bytes to load. Use either `file` or `src`.
   *
   * @example
   * ```tsx
   * <XlsxViewer file={await uploadedFile.arrayBuffer()} fileName={uploadedFile.name} />
   * ```
   */
  file?: ArrayBuffer;
  /**
   * Optional display and download name for the workbook.
   *
   * @example
   * ```tsx
   * <XlsxViewer file={buffer} fileName="forecast.xlsx" />
   * ```
   */
  fileName?: string;
  /**
   * Chooses the text each cell puts on the clipboard when the selection is copied or cut.
   * By default a cell copies the text it displays, as Excel does. The result is used for both
   * the plain-text and HTML clipboard formats. Copying and pasting within the viewer keeps
   * exact values and number formats either way.
   *
   * @example
   * ```tsx
   * // Copy numbers at full precision: 1234.56789012345 instead of 1,234.57.
   * <XlsxViewer
   *   file={buffer}
   *   formatCopiedCell={({ raw, formatted, isDate }) =>
   *     typeof raw === "number" && !isDate ? String(raw) : formatted}
   * />
   * ```
   */
  formatCopiedCell?: XlsxCopiedCellFormatter;
  /**
   * Chooses the text the grid shows for a cell, in place of the text its Excel number format
   * produces. Return null or undefined to keep Excel's text. Empty cells are not passed in.
   *
   * This changes display only: the stored value, formulas, conditional formatting rules, the
   * formula bar, the cell editor and exported XLSX files are unaffected. Use `setCellStyle` with a
   * `numberFormat` for formatting that should be saved in the file. The custom text is what the
   * grid measures for overflow, shrink-to-fit and autofit, what `getCellDisplayValue` returns, and
   * the `formatted` text a copy uses by default.
   *
   * The formatter runs while the grid draws, so keep it fast and free of side effects. Pass a
   * stable function, for example from `React.useCallback`: a new function redraws every cell.
   *
   * @example
   * ```tsx
   * const usd = new Intl.NumberFormat("en-US", { style: "currency", currency: "USD", notation: "compact" });
   * const formatDisplayedCell = React.useCallback<XlsxDisplayedCellFormatter>(
   *   ({ col, raw, isDate }) => (col === 3 && typeof raw === "number" && !isDate ? usd.format(raw) : undefined),
   *   []
   * );
   * <XlsxViewer file={buffer} formatDisplayedCell={formatDisplayedCell} />
   * ```
   */
  formatDisplayedCell?: XlsxDisplayedCellFormatter;
  /**
   * Rejects files larger than this byte limit and renders `fileTooLargeState`.
   *
   * @default 25 * 1024 * 1024
   */
  maxFileSizeBytes?: number;
  /**
   * Disables workbook edits, paste, fill, undo/redo, and other mutation actions.
   *
   * @default false
   */
  readOnly?: boolean;
  /**
   * Automatically enables read-only mode for files larger than this byte threshold.
   * Set to `0` to disable the automatic switch.
   *
   * @default 0
   */
  readOnlyAboveBytes?: number;
  /**
   * Includes hidden and very hidden workbook sheets in the sheet tabs and controller state.
   *
   * @default false
   */
  showHiddenSheets?: boolean;
  /**
   * Skips supplemental viewer metadata and uses the bundled native workbook metadata.
   * This is automatically used for legacy `.xls` files.
   *
   * @default false
   */
  skipXmlParsing?: boolean;
  /**
   * Remote workbook URL to fetch and load. Use either `src` or `file`.
   *
   * @example
   * ```tsx
   * <XlsxViewer src="/workbooks/report.xlsx" />
   * ```
   */
  src?: string;
  /**
   * Uses a worker for parsing, chart rendering, export, and read-only queries when available.
   * Falls back to the main thread if the worker cannot run. Set false to disable workers entirely.
   *
   * @default true
   */
  useWorker?: boolean;
}

export interface XlsxViewerLayout {
  /** Frozen row and column counts on the active worksheet, or null when unfrozen. */
  frozenPanes: XlsxFreezePanes | null;
  /** Whether freeze and unfreeze are available on the active worksheet. */
  canChangeFreezePanes?: boolean;
  /** Whether rows and columns can be hidden or revealed on the active worksheet. */
  canChangeVisibility?: boolean;
  /** Whether the current selection can be used as a freeze boundary. */
  canFreezePanes: boolean;
  /** Hide selected rows, or an inclusive, zero-based row interval. */
  hideRows: (start?: number, end?: number) => void;
  /** Reveal hidden rows in the selection or an inclusive, zero-based row interval. */
  unhideRows: (start?: number, end?: number) => void;
  /** Hide selected columns, or an inclusive, zero-based column interval. */
  hideColumns: (start?: number, end?: number) => void;
  /** Reveal hidden columns in the selection or an inclusive, zero-based column interval. */
  unhideColumns: (start?: number, end?: number) => void;
  /** Freeze rows above and columns left of the given cell, defaulting to the selected header or active cell. */
  freezePanes: (cell?: XlsxCellAddress) => void;
  /** Remove the freeze boundary on the active worksheet. */
  unfreezePanes: () => void;
}

export interface XlsxViewerController extends XlsxViewerPivots, XlsxViewerLayout {
  readonly workbookIdentity: object;
  /** Replace the current package as a single undoable edit. */
  transformWorkbook(
    transform: (bytes: Uint8Array, activeSheet: string, locale: string) => { bytes: Uint8Array; activeSheetName?: string },
    group?: string,
    signal?: AbortSignal,
  ): Promise<void>;
  /** Applies a batch to the named active sheet as one undo step. */
  applyCellEdits(sheetName: string, edits: readonly XlsxCellEdit[], turnId?: string): void;
  readonly undoTurnId?: string;
  readonly redoTurnId?: string;
  subscribeToRevision(listener: () => void): () => void;
  readonly revealCell?: XlsxCellAddress;
  revealRange(range: XlsxCellRange): void;
  activeCell: XlsxCellAddress | null;
  activeCellAddress: string | null;
  activeSheet: XlsxSheetData | null;
  activeSheetIndex: number;
  activeTab: XlsxWorkbookTab | null;
  activeTabIndex: number;
  canDownload: boolean;
  canExport: boolean;
  canLoadDeferred: boolean;
  canRedo: boolean;
  canUndo: boolean;
  canZoomIn: boolean;
  canZoomOut: boolean;
  /** Adds a Duke-supported form control to a visible worksheet and returns its worksheet-local index. */
  addFormControl: (input: XlsxFormControlInput, sheetIndex?: number) => number | null;
  clearSelectedCells: () => void;
  clearSelection: () => void;
  /** Removes all render-only range highlights. */
  clearHighlightedRanges: () => void;
  /** Replaces the highlights with validated A1 ranges. Returns false without changing state if any reference cannot be resolved. */
  highlightRanges: (references: string | readonly string[], options?: XlsxHighlightRangeOptions) => boolean;
  highlightedRanges: XlsxRangeHighlight[];
  continueDeferredLoad: () => void;
  copySelectionToClipboard: (options?: XlsxCopyOptions) => Promise<boolean>;
  defaultZoomScale: number;
  deferredLoadFileSize: number | null;
  defineNamedRange: (name: string, range?: XlsxCellRange | null) => void;
  displayFileName: string;
  /** The `formatDisplayedCell` option this controller was created with, if any. */
  formatDisplayedCell?: XlsxDisplayedCellFormatter;
  locale: string;
  /** Resolved UI text after applying locale defaults and message overrides. */
  messages: XlsxViewerMessages;
  download: () => Promise<void>;
  charts: XlsxChart[];
  chartsheets: XlsxChartsheet[];
  exportCsv: () => void;
  exportXlsx: () => Promise<void>;
  /** Resolves to the current workbook as XLSX bytes, or null before an editable model loads. */
  renderChartAsync?: import("./chart-renderer-types").RenderChartAsync;
  getXlsxBytes: () => Promise<Uint8Array | null>;
  error: Error | null;
  file?: ArrayBuffer;
  fillSelection: (targetRange: XlsxCellRange) => void;
  clearSelectedChart: () => void;
  clearSelectedChartElement: () => void;
  clearSelectedImage: () => void;
  getChartById: (id: string) => XlsxChart | null;
  getChartSeriesFormula: (chartId: string, seriesIndex: number) => string;
  getChartsheetById: (id: string) => XlsxChartsheet | null;
  formControls: XlsxFormControl[];
  getSheetCharts: (sheetIndex?: number) => XlsxChart[];
  getSheetFormControls: (sheetIndex?: number) => XlsxFormControl[];
  /** Resolves a list/dropdown input range to its current formatted item labels. */
  getFormControlItems: (controlIndex: number, sheetIndex?: number) => string[];
  getImageById: (id: string) => XlsxImage | null;
  getSheetImages: (sheetIndex?: number) => XlsxImage[];
  getSheetShapes: (sheetIndex?: number) => XlsxShape[];
  getClipboardData: (options?: XlsxCopyOptions) => XlsxClipboardData | null;
  /** The text the grid shows for a cell, including any `formatDisplayedCell` override. */
  getCellDisplayValue: (cell?: XlsxCellAddress | null) => string;
  getCellFormula: (cell?: XlsxCellAddress | null) => string;
  getCellSnapshotAsync?: (workbookSheetIndex: number, row: number, col: number) => Promise<{
    displayValue: string;
    formula: string;
  }>;
  isLoadDeferred: boolean;
  isLoading: boolean;
  isChartsLoading: boolean;
  isWorkerBacked?: boolean;
  images: XlsxImage[];
  moveChartBy: (id: string, deltaX: number, deltaY: number) => void;
  shapes: XlsxShape[];
  /** Merges the selection; defaults to preserving its existing alignment. */
  mergeSelection: (mode?: XlsxMergeMode) => void;
  maxZoomScale: number;
  minZoomScale: number;
  moveImageBy: (id: string, deltaX: number, deltaY: number) => void;
  removeActiveSheet: () => void;
  /** Removes a Duke-supported control by its worksheet-local index. */
  removeFormControl: (controlIndex: number, sheetIndex?: number) => boolean;
  readOnly: boolean;
  recalculate: () => void;
  revision: number;
  resetZoom: () => void;
  resizeChartBy: (
    id: string,
    handle: XlsxImageResizeHandlePosition,
    deltaX: number,
    deltaY: number
  ) => void;
  resizeImageBy: (
    id: string,
    handle: XlsxImageResizeHandlePosition,
    deltaX: number,
    deltaY: number
  ) => void;
  resizeColumn: (col: number | readonly number[], widthPx: number) => void;
  resizeRow: (row: number | readonly number[], heightPx: number) => void;
  redo: () => void;
  /** Reads browser clipboard representations. Pass paste-event data to retain image and text fallbacks. */
  pasteFromClipboard: (clipboardData?: DataTransfer) => Promise<boolean>;
  pasteStructuredClipboardData: (payload: string) => boolean;
  pasteText: (text: string) => boolean;
  selectedRangeAddress: string | null;
  selectedValue: string;
  selectedFormula: string;
  /**
   * Sets the formula for a cell in the active worksheet.
   *
   * Pass an A1-style formula body or formula string, for example `"SUM(A1:A3)"`
   * or `"=SUM(A1:A3)"`. The mutation is recorded in undo history and is included
   * in exported workbook bytes.
   *
   * @param cell Zero-based row and column address in the active worksheet.
   * @param formula Formula text to write. Pass an empty string to clear the formula.
   */
  setCellFormula: (cell: XlsxCellAddress, formula: string) => void;
  /**
   * Applies persisted Excel style properties to a cell in the active worksheet.
   *
   * This mutates workbook data, records undo history, refreshes the viewer, and
   * is included in exported XLSX bytes. Use the `getCellStyle` viewer prop only
   * for render-time CSS overrides that should not modify the workbook.
   *
   * @param cell Zero-based row and column address in the active worksheet.
   * @param style Partial Excel style patch to apply to the target cell.
   */
  setCellStyle: (cell: XlsxCellAddress, style: XlsxCellStyleInput) => void;
  /** Applies individual cell styles as one undoable workbook edit. */
  setCellStyles: (updates: ReadonlyArray<{ cell: XlsxCellAddress; style: XlsxCellStyleInput }>) => void;
  /**
   * Sets the value for a cell in the active worksheet.
   *
   * User-entered strings are coerced to booleans or numbers when they match
   * Excel-like input. Prefix text with an apostrophe to force literal text.
   *
   * @param cell Zero-based row and column address in the active worksheet.
   * @param value Text entered by the user.
   */
  setCellValue: (cell: XlsxCellAddress, value: string) => void;
  /**
   * Applies persisted Excel style properties to every cell in a range.
   *
   * This mutates workbook data, records undo history, refreshes the viewer, and
   * is included in exported XLSX bytes.
   *
   * @param range Zero-based cell range in the active worksheet.
   * @param style Partial Excel style patch to apply to the target range.
   */
  setRangeStyle: (range: XlsxCellRange | readonly XlsxCellRange[], style: XlsxCellStyleInput) => void;
  setZoomScale: (zoomScale: number) => void;
  selectCell: (cell: XlsxCellAddress, options?: { extend?: boolean }) => void;
  selectChart: (id: string | null) => void;
  selectChartElement: (selection: XlsxChartElementSelection | null) => void;
  selectRange: (range: XlsxCellRange) => void;
  selectRanges: (ranges: readonly XlsxCellRange[], activeCorner?: "start" | "end") => void;
  /** Selected areas in selection order. The last area is the active selection. */
  selectionRanges: readonly XlsxCellRange[];
  selection: XlsxCellRange | null;
  setActiveSheetIndex: (index: number) => void;
  setActiveTabIndex: (index: number) => void;
  selectedChart: XlsxChart | null;
  selectedChartElement: XlsxChartElementSelection | null;
  selectedChartFormula: string | null;
  selectedChartId: string | null;
  selectedCellFormula: string;
  selectedFormulaTarget: XlsxFormulaTarget;
  selectedImage: XlsxImage | null;
  selectedImageId: string | null;
  setSelectedFormula: (formula: string) => boolean;
  setSelectedCellFormula: (formula: string) => void;
  /**
   * Applies persisted Excel style properties to the active cell.
   *
   * No-ops when there is no active cell, when editing is disabled, or when no
   * workbook is loaded. The mutation is recorded in undo history and is included
   * in exported XLSX bytes.
   *
   * @param style Partial Excel style patch to apply to the active cell.
   */
  setSelectedCellStyle: (style: XlsxCellStyleInput) => void;
  setSelectedCellValue: (value: string) => void;
  sheets: XlsxSheetData[];
  src?: string;
  sortState: XlsxTableSortState | null;
  sortTable: (tableName: string, columnIndex: number, direction: XlsxTableSortDirection) => void;
  setChartSeriesFormula: (chartId: string, seriesIndex: number, formula: string) => boolean;
  selectImage: (id: string | null) => void;
  setChartRect: (id: string, rect: XlsxImageRect, layout?: XlsxDrawingLayout) => void;
  setImageRect: (id: string, rect: XlsxImageRect, layout?: XlsxDrawingLayout) => void;
  arrangeDrawing: (kind: "image" | "chart", id: string, order: XlsxDrawingOrder) => Promise<boolean>;
  /** Pastes a browser-readable Office drawing or image at the active cell. */
  pasteDrawingFromClipboard: (data?: string | Blob) => Promise<boolean>;
  changeChartType: (id: string, type: string) => Promise<boolean>;
  getRowsBatchAsync?: (workbookSheetIndex: number, startRow: number, rowCount: number) => Promise<unknown[] | null>;
  /** Reads the populated cells for a single worksheet axis. Used by worker-backed viewers. */
  getAutofitCellsAsync?: (workbookSheetIndex: number, axis: "column" | "row", index: number) => Promise<unknown[]>;
  /** Whether the controller permits grid resizing after applying read-only size limits. */
  canResize?: boolean;
  tables: XlsxTable[];
  tabs: XlsxWorkbookTab[];
  undo: () => void;
  unmergeSelection: () => void;
  updateChart: (id: string, patch: Partial<XlsxChart>) => void;
  /** Updates a Duke-supported control and participates in undo/redo and export. */
  updateFormControl: (controlIndex: number, patch: XlsxFormControlPatch, sheetIndex?: number) => boolean;
  workbook: Workbook | null;
  zoomIn: () => void;
  zoomOut: () => void;
  zoomScale: number;
  getActiveWorksheet: () => Worksheet | null;
  addSheet: (name?: string) => void;
}

export interface XlsxViewerSelection {
  activeCell: XlsxCellAddress | null;
  activeCellAddress: string | null;
  clearSelection: () => void;
  selectedRangeAddress: string | null;
  selectCell: (cell: XlsxCellAddress, options?: { extend?: boolean }) => void;
  selectRange: (range: XlsxCellRange) => void;
  selectRanges: (ranges: readonly XlsxCellRange[], activeCorner?: "start" | "end") => void;
  /** Selected areas in selection order. The last area is the active selection. */
  selectionRanges: readonly XlsxCellRange[];
  selection: XlsxCellRange | null;
}

export interface XlsxViewerZoom {
  canZoomIn: boolean;
  canZoomOut: boolean;
  defaultZoomScale: number;
  maxZoomScale: number;
  minZoomScale: number;
  resetZoom: () => void;
  setZoomScale: (zoomScale: number) => void;
  zoomIn: () => void;
  zoomOut: () => void;
  zoomScale: number;
}

export interface XlsxCustomMenuAction {
  id: string;
  label: string;
  disabled?: boolean;
  run(context: XlsxContextMenuContext, signal: AbortSignal): void | Promise<void>;
}

export type XlsxCellEdit = { cell: XlsxCellAddress } & (
  | { kind: "value" | "formula" | "numberFormat"; text: string }
  | { kind: "fill"; color: string }
);

export type XlsxContextMenuActionId =
  | `custom:${string}`
  | "bringToFront" | "bringForward" | "sendBackward" | "sendToBack"
  | "arrange" | "changeChartType"
  | `chartType:${string}` | `chartFamily:${string}`
  | "cut" | "copy" | "paste" | "clearContents" | "editCell"
  | "undo" | "redo" | "mergeCells" | "mergeAndCenter" | "mergeAcross" | "unmergeCells"
  | "sortAscending" | "sortDescending"
  | "refreshPivotTable" | "showPivotDetails" | "togglePivotFieldList"
  | "rowHeight" | "columnWidth" | "hideRows" | "unhideRows" | "hideColumns" | "unhideColumns"
  | "selectRow" | "selectColumn" | "selectAll";

export interface XlsxContextMenuAction {
  id: XlsxContextMenuActionId;
  label: string;
  shortcut?: string;
  disabled?: boolean;
  destructive?: boolean;
  separatorBefore?: boolean;
  checked?: boolean;
  children?: XlsxContextMenuAction[];
}

export type XlsxDrawingOrder = "bringToFront" | "bringForward" | "sendBackward" | "sendToBack";

export interface XlsxContextMenuContext {
  kind: "cell" | "row" | "column" | "sheet" | "image" | "chart";
  image?: XlsxImage;
  chart?: XlsxChart;
  cell: XlsxCellAddress;
  selection: XlsxCellRange;
  selectionRanges?: readonly XlsxCellRange[];
  sheetIndex: number;
  sheetName: string;
  readOnly: boolean;
}

export interface XlsxHiddenRangeMarkerRenderProps {
  axis: "row" | "column";
  /** Inclusive, zero-based worksheet indices. */
  start: number;
  end: number;
  readOnly: boolean;
  /** Whether this range can be revealed, including session-only changes. */
  canUnhide: boolean;
  label: string;
  unhide: () => void;
  defaultNode: React.ReactNode;
}

export interface XlsxContextMenuRenderProps {
  context: XlsxContextMenuContext;
  actions: XlsxContextMenuAction[];
  /** Returns whether the command completed; failures remain visible in the menu. */
  runAction: (actionId: XlsxContextMenuActionId) => Promise<boolean>;
  closeMenu: () => void;
  /** Aborted when the menu closes or its selection expires. */
  signal: AbortSignal;
  /** Applies a synchronous custom mutation, then closes the menu. Rejects stale or read-only menus. */
  commit: (apply: (context: XlsxContextMenuContext) => void) => boolean;
  /** Viewport coordinates. The menu container handles positioning and edge clamping. */
  position: { x: number; y: number };
  isDark: boolean;
  busy: boolean;
  error: string | null;
  defaultNode: React.ReactNode;
}

export interface XlsxViewerEditing {
  addSheet: (name?: string) => void;
  addFormControl: (input: XlsxFormControlInput, sheetIndex?: number) => number | null;
  canRedo: boolean;
  canUndo: boolean;
  clearSelectedCells: () => void;
  copySelectionToClipboard: (options?: XlsxCopyOptions) => Promise<boolean>;
  defineNamedRange: (name: string, range?: XlsxCellRange | null) => void;
  fillSelection: (targetRange: XlsxCellRange) => void;
  formControls: XlsxFormControl[];
  getClipboardData: (options?: XlsxCopyOptions) => XlsxClipboardData | null;
  getCellDisplayValue: (cell?: XlsxCellAddress | null) => string;
  getCellFormula: (cell?: XlsxCellAddress | null) => string;
  getFormControlItems: (controlIndex: number, sheetIndex?: number) => string[];
  getSheetFormControls: (sheetIndex?: number) => XlsxFormControl[];
  mergeSelection: (mode?: XlsxMergeMode) => void;
  pasteFromClipboard: XlsxViewerController["pasteFromClipboard"];
  pasteStructuredClipboardData: (payload: string) => boolean;
  pasteText: (text: string) => boolean;
  removeActiveSheet: () => void;
  removeFormControl: (controlIndex: number, sheetIndex?: number) => boolean;
  readOnly: boolean;
  redo: () => void;
  selectedCellFormula: string;
  selectedChartFormula: string | null;
  selectedFormula: string;
  selectedFormulaTarget: XlsxFormulaTarget;
  selectedValue: string;
  /**
   * Sets the formula for a cell in the active worksheet.
   *
   * @param cell Zero-based row and column address in the active worksheet.
   * @param formula Formula text to write. Pass an empty string to clear the formula.
   */
  setCellFormula: (cell: XlsxCellAddress, formula: string) => void;
  /**
   * Applies persisted Excel style properties to a cell in the active worksheet.
   *
   * The mutation is recorded in undo history and is included in exported XLSX
   * bytes. This is different from the `getCellStyle` render override prop.
   *
   * @param cell Zero-based row and column address in the active worksheet.
   * @param style Partial Excel style patch to apply to the target cell.
   */
  setCellStyle: (cell: XlsxCellAddress, style: XlsxCellStyleInput) => void;
  /** Applies individual cell styles as one undoable workbook edit. */
  setCellStyles: (updates: ReadonlyArray<{ cell: XlsxCellAddress; style: XlsxCellStyleInput }>) => void;
  /**
   * Sets the value for a cell in the active worksheet.
   *
   * @param cell Zero-based row and column address in the active worksheet.
   * @param value Text entered by the user.
   */
  setCellValue: (cell: XlsxCellAddress, value: string) => void;
  /**
   * Applies persisted Excel style properties to every cell in a range.
   *
   * @param range Zero-based cell range in the active worksheet.
   * @param style Partial Excel style patch to apply to the target range.
   */
  setRangeStyle: (range: XlsxCellRange | readonly XlsxCellRange[], style: XlsxCellStyleInput) => void;
  setSelectedFormula: (formula: string) => boolean;
  setSelectedCellFormula: (formula: string) => void;
  /**
   * Applies persisted Excel style properties to the active cell.
   *
   * @param style Partial Excel style patch to apply to the active cell.
   */
  setSelectedCellStyle: (style: XlsxCellStyleInput) => void;
  setSelectedCellValue: (value: string) => void;
  undo: () => void;
  unmergeSelection: () => void;
  updateFormControl: (controlIndex: number, patch: XlsxFormControlPatch, sheetIndex?: number) => boolean;
}

export interface XlsxViewerTables {
  sortState: XlsxTableSortState | null;
  sortTable: (tableName: string, columnIndex: number, direction: XlsxTableSortDirection) => void;
  tables: XlsxTable[];
}

export interface XlsxViewerImages {
  arrangeDrawing: XlsxViewerController["arrangeDrawing"];
  changeChartType: XlsxViewerController["changeChartType"];
  pasteDrawingFromClipboard: XlsxViewerController["pasteDrawingFromClipboard"];
  charts: XlsxChart[];
  clearSelectedChart: () => void;
  clearSelectedChartElement: () => void;
  clearSelectedImage: () => void;
  getChartById: (id: string) => XlsxChart | null;
  getChartSeriesFormula: (chartId: string, seriesIndex: number) => string;
  getSheetCharts: (sheetIndex?: number) => XlsxChart[];
  getImageById: (id: string) => XlsxImage | null;
  getSheetImages: (sheetIndex?: number) => XlsxImage[];
  images: XlsxImage[];
  moveChartBy: (id: string, deltaX: number, deltaY: number) => void;
  moveImageBy: (id: string, deltaX: number, deltaY: number) => void;
  isChartsLoading: boolean;
  readOnly: boolean;
  resizeChartBy: (
    id: string,
    handle: XlsxImageResizeHandlePosition,
    deltaX: number,
    deltaY: number
  ) => void;
  resizeImageBy: (
    id: string,
    handle: XlsxImageResizeHandlePosition,
    deltaX: number,
    deltaY: number
  ) => void;
  selectedChart: XlsxChart | null;
  selectedChartElement: XlsxChartElementSelection | null;
  selectedChartFormula: string | null;
  selectedChartId: string | null;
  selectedImage: XlsxImage | null;
  selectedImageId: string | null;
  selectChart: (id: string | null) => void;
  selectChartElement: (selection: XlsxChartElementSelection | null) => void;
  selectImage: (id: string | null) => void;
  setChartSeriesFormula: (chartId: string, seriesIndex: number, formula: string) => boolean;
  setChartRect: (id: string, rect: XlsxImageRect, layout?: XlsxDrawingLayout) => void;
  setImageRect: (id: string, rect: XlsxImageRect, layout?: XlsxDrawingLayout) => void;
  updateChart: (id: string, patch: Partial<XlsxChart>) => void;
}

export interface XlsxViewerCharts {
  activeTab: XlsxWorkbookTab | null;
  activeTabIndex: number;
  arrangeDrawing: XlsxViewerController["arrangeDrawing"];
  changeChartType: XlsxViewerController["changeChartType"];
  pasteDrawingFromClipboard: XlsxViewerController["pasteDrawingFromClipboard"];
  charts: XlsxChart[];
  chartsheets: XlsxChartsheet[];
  clearSelectedChart: () => void;
  clearSelectedChartElement: () => void;
  getChartById: (id: string) => XlsxChart | null;
  getChartSeriesFormula: (chartId: string, seriesIndex: number) => string;
  getChartsheetById: (id: string) => XlsxChartsheet | null;
  getSheetCharts: (sheetIndex?: number) => XlsxChart[];
  isChartsLoading: boolean;
  moveChartBy: (id: string, deltaX: number, deltaY: number) => void;
  readOnly: boolean;
  resizeChartBy: (
    id: string,
    handle: XlsxImageResizeHandlePosition,
    deltaX: number,
    deltaY: number
  ) => void;
  selectChart: (id: string | null) => void;
  selectedChart: XlsxChart | null;
  selectedChartElement: XlsxChartElementSelection | null;
  selectedChartFormula: string | null;
  selectedChartId: string | null;
  selectChartElement: (selection: XlsxChartElementSelection | null) => void;
  setChartSeriesFormula: (chartId: string, seriesIndex: number, formula: string) => boolean;
  setActiveTabIndex: (index: number) => void;
  setChartRect: (id: string, rect: XlsxImageRect, layout?: XlsxDrawingLayout) => void;
  tabs: XlsxWorkbookTab[];
  updateChart: (id: string, patch: Partial<XlsxChart>) => void;
}

export type XlsxSheetThumbnailResolution =
  | number
  | {
      maxHeight?: number;
      maxWidth?: number;
    };

export interface UseXlsxViewerThumbnailsOptions {
  includeHeaders?: boolean;
  resolution?: XlsxSheetThumbnailResolution;
}

export interface XlsxSheetThumbnail {
  aspectRatio: number;
  contentHeight: number;
  contentWidth: number;
  height: number;
  paint: (canvas: HTMLCanvasElement | null) => boolean;
  sheet: XlsxSheetData;
  sheetIndex: number;
  sourceRange: XlsxCellRange;
  width: number;
  workbookSheetIndex: number;
}

export interface XlsxViewerThumbnails {
  paintThumbnail: (sheetIndex: number, canvas: HTMLCanvasElement | null) => boolean;
  thumbnails: XlsxSheetThumbnail[];
}

export interface XlsxTableHeaderMenuRenderProps {
  kind?: "table" | "pivot";
  pivot?: XlsxPivotTableHeaderMenuRenderProps;
  defaultNode?: React.ReactNode;
  /** Address of the table header cell that owns this menu. */
  cell: XlsxCellAddress;
  /** Table column metadata for the active header. */
  column: XlsxTableColumn;
  /** Current sort direction for this column, or `null` when unsorted. */
  direction: XlsxTableSortDirection | null;
  /** Sorts the table by this column in ascending order. */
  sortAscending: () => void;
  /** Sorts the table by this column in descending order. */
  sortDescending: () => void;
  /** Table metadata for the active header. */
  table: XlsxTable;
  /** Built-in trigger text/icon. Useful when composing your own trigger button. */
  triggerIcon: string;
  /** Props that must be applied to your menu trigger button so grid selection does not receive the click. */
  triggerProps: React.ButtonHTMLAttributes<HTMLButtonElement>;
}

export interface XlsxActiveCellOverlayRenderProps {
  /** Address of the active cell. For merged cells this is the merge anchor. */
  cell: XlsxCellAddress;
  /**
   * Pixel rect of the active cell (spanning the full merge) within the grid's scroll content,
   * at the current zoom. The rendered node is already positioned to fill this rect.
   */
  rect: XlsxImageRect;
}

export interface XlsxCellEditorContext {
  cell: XlsxCellAddress;
  sheetIndex: number;
  sheetName: string;
  /** The saved cell input before editing started, including a leading equals sign for formulas. */
  originalValue: string;
  /** The interaction that opened this editing session. */
  trigger: "double-click" | "typing" | "keyboard" | "context-menu";
}

export interface XlsxCellEditorSession {
  context: XlsxCellEditorContext;
  value: string;
  isPreview: boolean;
  /** Aborted when editing ends or the target changes. Pass to asynchronous requests. */
  signal: AbortSignal;
  /** Reads the latest draft, or null after this session ends. */
  getValue: () => string | null;
  /** Replaces the draft without writing to the workbook. Returns false after this session ends. */
  setValue: (value: string) => boolean;
  /** Replaces the draft for review. Leaving the editor cancels an unconfirmed preview. */
  preview: (value: string) => boolean;
  /** Restores the draft from before the preview and keeps editing. */
  discardPreview: () => boolean;
  /** Saves the supplied input, or the current draft, using the existing undo history. */
  commit: (value?: string) => boolean;
  /** Ends editing without saving. */
  cancel: () => boolean;
  /** Returns focus to the built-in input. */
  focus: () => boolean;
}

export interface XlsxCellEditorOverlayRenderProps extends XlsxCellEditorSession {
  /** The live editor element, for anchoring and scoped visual effects. */
  editorElement: HTMLDivElement;
  /** The expanded editor rectangle in viewport pixels. The overlay container already fills it. */
  rect: XlsxImageRect;
}

export interface XlsxSelectionPopoverContext {
  cell: XlsxCellAddress;
  selection: XlsxCellRange;
  sheetIndex: number;
  sheetName: string;
  readOnly: boolean;
}

export interface XlsxSelectionPopoverRenderProps {
  context: XlsxSelectionPopoverContext;
  /** The visible selection rectangle in viewport pixels. The container already fills it. */
  rect: XlsxImageRect;
  /** Aborted when the selection changes, editing starts, or the popover closes. */
  signal: AbortSignal;
  /** Saves a formula in the active cell and closes. Returns false for stale or read-only selections. */
  applyFormula: (formula: string) => boolean;
  /** Runs a synchronous custom mutation for the current selection and closes. */
  commit: (apply: (context: XlsxSelectionPopoverContext) => void) => boolean;
  close: () => void;
}

export interface XlsxCellStyleContext {
  /** Address of the cell being styled. */
  cell: XlsxCellAddress;
  /** True when the cell is part of a selected chart's highlighted source range. */
  hasChartHighlight: boolean;
  /** True when a conditional format (color scale, data bar, or icon set) applies to the cell. */
  hasConditionalFormat: boolean;
  /** True when the cell has a hyperlink. */
  hasHyperlink: boolean;
  /** True when the cell has a data validation rule. */
  hasValidation: boolean;
  /** True when the cell is the anchor of a merged range. */
  isMerged: boolean;
  /** True when the cell is a table header cell. */
  isTableHeader: boolean;
  /**
   * The fully resolved style the viewer computed for this cell, combining the workbook's
   * own formatting with the viewer's built-in styling. Treat this as read-only; returning
   * a partial style from `getCellStyle` merges on top of it.
   */
  resolvedStyle: React.CSSProperties;
  /** Display name of the sheet the cell belongs to. */
  sheetName: string;
  /** The cell's resolved display value. */
  value: string;
  /** Workbook sheet index of the cell's sheet. */
  workbookSheetIndex: number;
}

export interface XlsxViewerProviderProps extends UseXlsxViewerControllerOptions {
  /** Viewer UI and hooks that should share this provider's workbook controller. */
  children: React.ReactNode;
  /**
   * Existing controller to provide instead of creating one from `file`, `src`, or other controller options.
   *
   * @example
   * ```tsx
   * const controller = useXlsxViewerController({ src: "/report.xlsx" });
   * return <XlsxViewerProvider controller={controller}><XlsxViewer /></XlsxViewerProvider>;
   * ```
   */
  controller?: XlsxViewerController;
  /**
   * Uses the built-in dark worksheet/viewer palette.
   *
   * @default false
   */
  isDark?: boolean;
}

export interface XlsxViewerProps extends UseXlsxViewerControllerOptions {
  /** Render-only A1 ranges to highlight. Null or an empty array clears them; undefined leaves controller state alone. */
  highlightedRanges?: string | readonly string[] | null;
  /** Reveals the first newly highlighted range, including switching worksheets. Defaults to true. */
  autoScrollToHighlightedRanges?: boolean;
  /** Additional CSS class applied to the range highlight in both renderers. */
  highlightClassName?: string;
  /**
   * Allows row and column resizing even while editing is disabled by `readOnly`.
   *
   * @default false
   */
  allowResizeInReadOnly?: boolean;
  /** Class name applied to the root viewer shell. */
  className?: string;
  /**
   * Existing controller to render. Takes precedence over provider context and source props on this viewer.
   *
   * @example
   * ```tsx
   * const controller = useXlsxViewerController({ file, fileName: "model.xlsx" });
   * return <XlsxViewer controller={controller} />;
   * ```
   */
  controller?: XlsxViewerController;
  /** Content shown when no workbook has been loaded. */
  emptyState?: React.ReactNode;
  /**
   * Animates the selection rectangle in canvas mode.
   *
   * @default true
   */
  enableCanvasSelectionAnimation?: boolean;
  /**
   * Enables pinch zoom and modifier-key wheel zoom inside the viewer.
   *
   * @default true
   */
  enableGestureZoom?: boolean;
  /**
   * Renders worksheets with the canvas renderer. Set to `false` to use the DOM table renderer.
   *
   * @default true
   * @example
   * ```tsx
   * <XlsxViewer experimentalCanvas={false} />
   * ```
   */
  experimentalCanvas?: boolean;
  /** Content shown for non-size load errors, or a function that receives the thrown error. */
  errorState?: React.ReactNode | ((error: Error) => React.ReactNode);
  /** Content shown when `maxFileSizeBytes` rejects a file. */
  fileTooLargeState?: React.ReactNode | ((props: XlsxFileTooLargeRenderProps) => React.ReactNode);
  /** Transient grid text. Leaves the workbook, clipboard and editor input unchanged. */
  getCellPreview?: (cell: XlsxCellAddress, sheetName: string) => string | undefined;
  /**
   * Returns extra CSS style overrides for an individual cell. Called for every rendered cell
   * with the cell's address, sheet, resolved style, and contextual flags. Return `undefined`
   * (or `null`) to leave a cell untouched, or a partial style object that merges on top of the
   * viewer's resolved style. Use this as an escape hatch for custom per-cell styling such as
   * highlights, outlines, or status tints, without forking the workbook data.
   *
   * The DOM renderer applies every returned CSS property. The canvas renderer
   * (`experimentalCanvas`, the default) honors the subset it can paint: `backgroundColor`,
   * `backgroundImage` gradients, `color`, the four `border*` sides, `padding`, `textAlign`,
   * `textDecoration`, `textOverflow`, and font properties. CSS-only effects such as `boxShadow`,
   * `outline`, or `animation` apply in the DOM renderer (`experimentalCanvas={false}`).
   *
   * Keep this callback stable (e.g. wrap it in `useCallback`) so cell styling is not recomputed
   * on every render. When the callback identity changes, the viewer re-resolves and repaints
   * cell styles.
   *
   * @example
   * ```tsx
   * const getCellStyle = React.useCallback<NonNullable<XlsxViewerProps["getCellStyle"]>>(
   *   ({ cell }) => (cell.row === 3 && cell.col === 1 ? { backgroundColor: "#dbeafe" } : undefined),
   *   []
   * );
   * return <XlsxViewer file={buffer} getCellStyle={getCellStyle} />;
   * ```
   */
  getCellStyle?: (context: XlsxCellStyleContext) => React.CSSProperties | null | undefined;
  /** Background color used for row-number, column-letter, and corner headers. */
  headerBackgroundColor?: string;
  /** Text color used for row-number and column-letter headers. */
  headerTextColor?: string;
  /**
   * CSS height for the viewer container.
   *
   * @example
   * ```tsx
   * <XlsxViewer height="70vh" />
   * ```
   */
  height?: React.CSSProperties["height"];
  /**
   * Uses the built-in dark worksheet/viewer palette.
   *
   * @default false
   */
  isDark?: boolean;
  /** Legacy loading element rendered while the workbook is being parsed. Prefer `loadingState` for new code. */
  loadingComponent?: React.ReactElement;
  /** Content shown while the workbook is being parsed. */
  loadingState?: React.ReactNode;
  /** Called when an editable button form control is activated. Duke preserves buttons but does not execute macros. */
  onFormControlAction?: (event: XlsxFormControlActionEvent) => void;
  /** Called after the built-in editor persists a checkbox, radio, list, dropdown, scrollbar, or spinner change. */
  onFormControlChange?: (event: XlsxFormControlChangeEvent) => void;
  /** Override the bundled Office chart renderer. */
  experimentalOfficeCharts?: OfficeCharts;
  /** Replaces the loading placeholder for chart metadata, chart rendering code, and map geometry. */
  renderChartLoading?: (props: XlsxChartLoadingRenderProps) => React.ReactNode;
  /** Adds host-defined commands to the menu for the current target. */
  getContextMenuActions?: (context: XlsxContextMenuContext) => readonly XlsxCustomMenuAction[];
  /** Replaces menu contents. Use runAction for built-in commands and closeMenu after custom commands. */
  renderContextMenu?: (props: XlsxContextMenuRenderProps) => React.ReactNode;
  /** Replaces the header marker for a contiguous hidden range. Return null to omit it. */
  renderHiddenRangeMarker?: (props: XlsxHiddenRangeMarkerRenderProps) => React.ReactNode;
  /** Enables cell and drawing right-click and keyboard context menus. Defaults to true. */
  enableContextMenu?: boolean;
  /** Class applied to the portaled menu container. */
  contextMenuClassName?: string;
  /** Styles applied to the portaled menu container. */
  contextMenuStyle?: React.CSSProperties & { [property: `--${string}`]: string | number | undefined };
  /**
   * Replaces built-in worksheet form-control rendering.
   * Apply `style` to the custom root and use `stopPropagation` on pointer/click handlers.
   * The supplied setters preserve Duke mutation, linked-cell, undo/redo, and change-event behavior.
   */
  renderFormControl?: (props: XlsxFormControlRenderProps) => React.ReactNode;
  /**
   * Replaces worksheet images while preserving their calculated rect and style.
   *
   * @example
   * ```tsx
   * <XlsxViewer renderImage={({ image, style }) => <img src={image.src} style={style} alt={image.description ?? ""} />} />
   * ```
   */
  renderImage?: (props: XlsxImageRenderProps) => React.ReactNode;
  /** Replaces the selected-image outline and resize handles. */
  renderImageSelection?: (props: XlsxImageSelectionRenderProps) => React.ReactNode;
  /**
   * Replaces the scroll viewport shell. Spread `viewportProps` onto the actual scrollable viewport element.
   *
   * @example
   * ```tsx
   * <XlsxViewer
   *   renderScroller={({ children, viewportProps }) => (
   *     <ScrollAreaPrimitive.Root className="h-full min-h-0 w-full min-w-0 flex-1">
   *       <ScrollAreaPrimitive.Viewport {...viewportProps}>{children}</ScrollAreaPrimitive.Viewport>
   *       <ScrollBar />
   *       <ScrollAreaPrimitive.Corner />
   *     </ScrollAreaPrimitive.Root>
   *   )}
   * />
   * ```
   */
  renderScroller?: (props: XlsxScrollerRenderProps) => React.ReactNode;
  /**
   * Toggles the default rounded outer shell.
   *
   * @default true
   */
  rounded?: boolean;
  /**
   * Disables workbook edits, paste, fill, undo/redo, and other mutation actions.
   *
   * @default false
   */
  readOnly?: boolean;
  /**
   * Border and accent color for the current selection.
   *
   * @example
   * ```tsx
   * <XlsxViewer selectionColor="#2563eb" />
   * ```
   */
  selectionColor?: string;
  /** Fill color used for the translucent selection overlay. */
  selectionFillColor?: string;
  /** Accent color used for selected row and column headers. */
  selectionHeaderColor?: string;
  /**
   * Replaces ordinary table and pivot header sort/filter trigger menus.
   * Pivot headers provide `kind: "pivot"` and a `pivot` context.
   * Apply `triggerProps` to your actual trigger button so clicks do not leak into grid selection.
   */
  renderTableHeaderMenu?: (props: XlsxTableHeaderMenuRenderProps) => React.ReactNode;
  /** Overrides only pivot header menus, taking precedence over renderTableHeaderMenu. */
  renderPivotTableHeaderMenu?: (props: XlsxPivotTableHeaderMenuRenderProps) => React.ReactNode;
  /** Color of the active pivot's field guides, shown while its field list is visible. */
  pivotTableHighlightColor?: string;
  /** Enables the built-in pivot pane. Hidden by default. */
  showPivotTableControls?: boolean;
  /** Share an editor from useXlsxPivotTableEditor with external field panes or toolbars. */
  pivotTableEditor?: XlsxPivotTableEditor;
  /** Replace pane content when showPivotTableControls is enabled and the field list is open. */
  renderPivotTableControls?: (props: XlsxPivotTableControlsRenderProps) => React.ReactNode;
  /**
   * Renders custom content positioned over the active cell. The returned node is placed in a
   * container that exactly covers the cell, so it can carry classes, data attributes, or refs
   * for measuring the cell with `getBoundingClientRect()`.
   *
   * The container ignores pointer events so grid interaction is unaffected; set
   * `pointerEvents: "auto"` on your own elements to make them interactive.
   *
   * @example
   * ```tsx
   * <XlsxViewer
   *   renderActiveCellOverlay={({ cell }) => (
   *     <div data-active-cell={`${cell.row}:${cell.col}`} style={{ height: "100%", width: "100%" }} />
   *   )}
   * />
   * ```
   */
  renderActiveCellOverlay?: (props: XlsxActiveCellOverlayRenderProps) => React.ReactNode;
  /** Styling for the built-in editor. Layout and text measurement remain managed by the viewer. */
  cellEditorStyle?: React.CSSProperties;
  /** Opt-in decoration and actions around the editing input. Nothing is rendered on cell selection. */
  renderCellEditorOverlay?: (props: XlsxCellEditorOverlayRenderProps) => React.ReactNode;
  /** Opt-in custom content around a selected cell or range. Hidden while editing. No default UI. */
  renderSelectionPopover?: (props: XlsxSelectionPopoverRenderProps) => React.ReactNode;
  /**
   * Shows worksheet images, charts, shapes, and form controls.
   *
   * @default true
   */
  showImages?: boolean;
  /**
   * Shows the built-in toolbar above the workbook grid.
   *
   * @default true
   */
  showDefaultToolbar?: boolean;
  /**
   * Replaces the toolbar area with a node or render function.
   *
   * @example
   * ```tsx
   * <XlsxViewer toolbar={(controller) => <button onClick={controller.download}>Download</button>} />
   * ```
   */
  toolbar?: React.ReactNode | ((controller: XlsxViewerController) => React.ReactNode);
}
