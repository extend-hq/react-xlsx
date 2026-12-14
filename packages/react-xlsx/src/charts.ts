import { chartMayReadCell } from "./value-edit";
import { parseWorkbookXml, serializeWorkbookXml } from "./workbook-xml";
import { getBuiltinChartColor, getBuiltinChartSurfaceStyle, resolveBuiltinChartColor } from "./builtin-chart-styles";
import type { Workbook } from "./duke-sheets/generated/duke_sheets_wasm.js";
import { collectChartsheetDrawingOrigins } from "./chartsheet-payload";
import { strFromU8, strToU8 } from "fflate";
import type { WorkbookImageAssets, WorkbookImageSheetOrigin } from "./images";
import type {
  XlsxCellAddress,
  XlsxChart,
  XlsxChartAxis,
  XlsxChartDataLabels,
  XlsxChartLegend,
  XlsxChartPointDataLabel,
  XlsxChartPointStyle,
  XlsxChartReference,
  XlsxChartRenderSource,
  XlsxChartSeries,
  XlsxChartTypeGroup,
  XlsxChartWall,
  XlsxChartsheet,
  XlsxImageAnchor,
  XlsxThemePalette,
  XlsxWorkbookTab
} from "./types";

const CHART_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const DRAWINGML_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";
const DRAWING_SPREADSHEET_NS = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships";
const CHART_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart";
const CHART_EX_REL_TYPE = "http://schemas.microsoft.com/office/2014/relationships/chartEx";
const CHART_STYLE_REL_TYPE = "http://schemas.microsoft.com/office/2011/relationships/chartStyle";
const CHART_COLOR_STYLE_REL_TYPE = "http://schemas.microsoft.com/office/2011/relationships/chartColorStyle";
const SERIES_COLORS = [
  "#4472c4",
  "#ed7d31",
  "#a5a5a5",
  "#ffc000",
  "#5b9bd5",
  "#70ad47",
  "#264478",
  "#9e480e",
  "#636363",
  "#997300"
];

export type ParsedChartSeriesFormula = {
  bubbleSizeFormula?: string;
  categoryFormula: string;
  nameFormula?: string;
  nameLiteral?: string;
  order: number;
  valueFormula: string;
};

function quoteSeriesFormulaString(value: string) {
  return `"${value.replace(/"/g, "\"\"")}"`;
}

function unquoteSeriesFormulaString(value: string) {
  const trimmed = value.trim();
  if (trimmed.length < 2 || !trimmed.startsWith("\"") || !trimmed.endsWith("\"")) {
    return null;
  }

  return trimmed.slice(1, -1).replace(/""/g, "\"");
}

function splitTopLevelSeriesArguments(value: string) {
  const args: string[] = [];
  let current = "";
  let doubleQuoted = false;
  let singleQuoted = false;
  let depth = 0;

  for (let index = 0; index < value.length; index += 1) {
    const char = value[index] ?? "";
    const next = value[index + 1] ?? "";

    if (doubleQuoted) {
      current += char;
      if (char === "\"" && next === "\"") {
        current += next;
        index += 1;
      } else if (char === "\"") {
        doubleQuoted = false;
      }
      continue;
    }

    if (singleQuoted) {
      current += char;
      if (char === "'" && next === "'") {
        current += next;
        index += 1;
      } else if (char === "'") {
        singleQuoted = false;
      }
      continue;
    }

    if (char === "\"") {
      doubleQuoted = true;
      current += char;
      continue;
    }

    if (char === "'") {
      singleQuoted = true;
      current += char;
      continue;
    }

    if (char === "(") {
      depth += 1;
      current += char;
      continue;
    }

    if (char === ")") {
      depth = Math.max(0, depth - 1);
      current += char;
      continue;
    }

    if (char === "," && depth === 0) {
      args.push(current.trim());
      current = "";
      continue;
    }

    current += char;
  }

  args.push(current.trim());
  return args;
}

function readSeriesNameFormula(series: XlsxChartSeries) {
  const raw = series.raw && typeof series.raw === "object" ? series.raw as Record<string, unknown> : null;
  return typeof raw?.name === "string" && raw.name.length > 0 ? raw.name : null;
}

export function buildChartSeriesFormula(chart: XlsxChart | null | undefined, seriesIndex: number) {
  const series = chart?.series[seriesIndex];
  if (!chart || !series) {
    return "";
  }

  const nameFormula = readSeriesNameFormula(series);
  const nameArgument = nameFormula ?? quoteSeriesFormulaString(series.name ?? `Series ${seriesIndex + 1}`);
  const categoryArgument = series.categoriesRef?.formula ?? "";
  const valueArgument = series.valuesRef?.formula ?? "";
  const orderArgument = String(seriesIndex + 1);
  const bubbleArgument = series.bubbleSizeRef?.formula;

  return [
    `=SERIES(${nameArgument}`,
    categoryArgument,
    valueArgument,
    orderArgument,
    ...(chart.chartType === "Bubble" || bubbleArgument ? [bubbleArgument ?? ""] : [])
  ].join(",") + ")";
}

export function parseChartSeriesFormula(formula: string, chart: XlsxChart | null | undefined): ParsedChartSeriesFormula | null {
  const trimmed = formula.trim();
  const withoutEquals = trimmed.startsWith("=") ? trimmed.slice(1).trim() : trimmed;
  const match = /^SERIES\s*\(([\s\S]*)\)$/i.exec(withoutEquals);
  if (!match) {
    return null;
  }

  const args = splitTopLevelSeriesArguments(match[1]);
  const isBubble = chart?.chartType === "Bubble";
  if (args.length < 4 || args.length > 5 || (isBubble && args.length !== 5)) {
    return null;
  }

  const [nameArg = "", categoryFormula = "", valueFormula = "", orderArg = "", bubbleSizeFormula] = args;
  if (!categoryFormula || !valueFormula) {
    return null;
  }

  const parsedOrder = Number(orderArg);
  if (!Number.isFinite(parsedOrder)) {
    return null;
  }

  const nameLiteral = unquoteSeriesFormulaString(nameArg);
  return {
    bubbleSizeFormula: bubbleSizeFormula && bubbleSizeFormula.length > 0 ? bubbleSizeFormula : undefined,
    categoryFormula,
    nameFormula: nameLiteral == null && nameArg.length > 0 ? nameArg : undefined,
    nameLiteral: nameLiteral ?? undefined,
    order: parsedOrder,
    valueFormula
  };
}

export function applyChartSeriesFormula(
  chart: XlsxChart,
  seriesIndex: number,
  formula: string,
  workbook: Workbook | null
) {
  const parsed = parseChartSeriesFormula(formula, chart);
  const currentSeries = chart.series[seriesIndex];
  if (!parsed || !currentSeries) {
    return null;
  }

  const categoriesRef: XlsxChartReference = {
    ...(currentSeries.categoriesRef ?? {}),
    formula: parsed.categoryFormula,
    values: parsed.categoryFormula === currentSeries.categoriesRef?.formula ? currentSeries.categoriesRef.values : undefined
  };
  const valuesRef: XlsxChartReference = {
    ...(currentSeries.valuesRef ?? {}),
    formula: parsed.valueFormula,
    values: parsed.valueFormula === currentSeries.valuesRef?.formula ? currentSeries.valuesRef.values : undefined
  };
  const bubbleSizeRef: XlsxChartReference | null = chart.chartType === "Bubble" || parsed.bubbleSizeFormula
    ? {
        ...(currentSeries.bubbleSizeRef ?? {}),
        formula: parsed.bubbleSizeFormula,
        values: parsed.bubbleSizeFormula === currentSeries.bubbleSizeRef?.formula ? currentSeries.bubbleSizeRef?.values : undefined
      }
    : currentSeries.bubbleSizeRef ?? null;
  const isUnresolved = (formula: string | undefined) => Boolean(
    workbook && formula && !resolveReferenceSheet(workbook, chart.workbookSheetIndex, formula).sheet
  );
  const resolveEditedReference = (
    reference: XlsxChartReference | null,
    currentReference: XlsxChartReference | null | undefined,
    currentValues: Array<number | string | null>,
    mode: "category" | "value"
  ) => {
    if (!workbook) return currentValues;
    if (reference?.formula === currentReference?.formula && isUnresolved(reference?.formula)) return currentValues;
    return resolveReferenceValues(workbook, chart.workbookSheetIndex, reference, mode);
  };
  const raw: Record<string, unknown> = {
    ...(currentSeries.raw ?? {}),
    unresolvedCategoriesReference: isUnresolved(categoriesRef.formula),
    unresolvedValuesReference: isUnresolved(valuesRef.formula),
    unresolvedBubbleSizeReference: isUnresolved(bubbleSizeRef?.formula),
    unresolvedNameReference: isUnresolved(parsed.nameFormula)
  };
  if (parsed.nameFormula) {
    raw.name = parsed.nameFormula;
  } else {
    delete raw.name;
  }

  const categories = resolveEditedReference(categoriesRef, currentSeries.categoriesRef, currentSeries.categories, "category");
  raw.chartCategoryReferenceValues = categories;
  raw.chartCategoryNumericValues = workbook
    ? resolveReferenceValues(workbook, chart.workbookSheetIndex, categoriesRef, "value")
    : currentSeries.raw?.chartCategoryNumericValues;
  const nextSeries: XlsxChartSeries = {
    ...currentSeries,
    bubbleSizeRef,
    bubbleSizes: resolveEditedReference(bubbleSizeRef, currentSeries.bubbleSizeRef, currentSeries.bubbleSizes ?? [], "value")
      .map((value) => typeof value === "number" && Number.isFinite(value) ? value : null),
    categories,
    categoriesRef,
    name: parsed.nameLiteral ?? (
      parsed.nameFormula === currentSeries.raw?.name && isUnresolved(parsed.nameFormula)
        ? currentSeries.name
        : parsed.nameFormula && workbook
          ? resolveSeriesName(workbook, chart.workbookSheetIndex, parsed.nameFormula)
          : parsed.nameFormula ?? currentSeries.name
    ),
    raw,
    values: resolveEditedReference(valuesRef, currentSeries.valuesRef, currentSeries.values, "value")
      .map((value) => typeof value === "number" && Number.isFinite(value) ? value : null),
    valuesRef
  };

  const hierarchy = currentSeries.raw?.chartHierarchyCategories as Array<Array<{ level: number; label: string }>> | undefined;
  if (hierarchy) {
    const changedReference = categoriesRef.formula !== currentSeries.categoriesRef?.formula;
    const resolvedHierarchy = changedReference ? buildEditedChartHierarchy(nextSeries) : hydrateChartHierarchy(nextSeries, hierarchy);
    if (resolvedHierarchy) {
      raw.chartHierarchyCategories = resolvedHierarchy;
      nextSeries.categories = resolvedHierarchy.map((point) => point?.find((entry) => entry.level === 0)?.label ?? null);
    } else delete raw.chartHierarchyCategories;
  }

  const sourceSeries = chart.raw?.officeSourceSeries as XlsxChartSeries[] | undefined;
  return {
    ...chart,
    raw: sourceSeries ? { ...chart.raw, officeSourceSeries: sourceSeries.map(series => series.id === currentSeries.id ? nextSeries : series) } : chart.raw,
    series: chart.series.map((series, index) => index === seriesIndex ? nextSeries : series),
    typeGroups: chart.typeGroups?.map((group) => ({
      ...group,
      series: group.series.map((series) => series.id === currentSeries.id ? nextSeries : series)
    }))
  };
}

function normalizeWorksheetVisibility(value: unknown): "hidden" | "veryHidden" | "visible" {
  return value === "hidden" || value === "veryHidden" ? value : "visible";
}
const EMU_PER_PIXEL = 9525;
const THEME_COLOR_INDEX_BY_NAME: Record<string, number> = {
  accent1: 4,
  accent2: 5,
  accent3: 6,
  accent4: 7,
  accent5: 8,
  accent6: 9,
  dk1: 1,
  dk2: 3,
  folHlink: 11,
  hlink: 10,
  lt1: 0,
  lt2: 2,
  tx1: 1,
  tx2: 3,
  bg1: 0,
  bg2: 2
};
const PRIMARY_CHART_TYPE_LOCAL_NAMES = [
  "barChart",
  "lineChart",
  "line3DChart",
  "stockChart",
  "radarChart",
  "scatterChart",
  "pieChart",
  "pie3DChart",
  "doughnutChart",
  "areaChart",
  "area3DChart",
  "bar3DChart",
  "ofPieChart",
  "bubbleChart",
  "surfaceChart",
  "surface3DChart"
] as const;

export type WorkbookChartOrigin = {
  anchorIndex: number;
  anchor: XlsxImageAnchor | null;
  chartPath: string | null;
  chartKind: "classic" | "modern";
  drawingPath: string;
  workbookSheetIndex: number;
};

export type WorkbookChartAssets = {
  chartOriginsById: Map<string, WorkbookChartOrigin>;
  chartsByWorkbookSheetIndex: XlsxChart[][];
  chartsheets: XlsxChartsheet[];
  tabs: XlsxWorkbookTab[];
};

type ChartStyleAppearance = {
  axisLabelColor?: string;
  axisLineColor?: string;
  chartAreaBorderColor?: string;
  chartAreaFillColor?: string;
  chartAreaNoFill?: boolean;
  paletteOffset?: number;
  textColor?: string;
  titleColor?: string;
};

function clampUnitInterval(value: number) {
  return Math.max(0, Math.min(1, value));
}

function isElementNode(node: Node | ChildNode | null | undefined): node is Element {
  return node != null && node.nodeType === 1;
}

function normalizeHexColor(value: string) {
  const hex = value.replace(/^#/, "");
  if (hex.length === 8) {
    return `#${hex.slice(2).toLowerCase()}`;
  }
  if (hex.length === 6) {
    return `#${hex.toLowerCase()}`;
  }
  return null;
}

function resolveColorFromXmlFragment(fragment: string, themePalette?: XlsxThemePalette | null) {
  if (!fragment) {
    return undefined;
  }

  const srgbMatch = fragment.match(/<a:srgbClr\b[^>]*\bval="([0-9a-fA-F]{6,8})"/i);
  if (srgbMatch?.[1]) {
    return normalizeHexColor(srgbMatch[1]) ?? undefined;
  }

  const schemeMatch = fragment.match(/<a:schemeClr\b[^>]*\bval="([^"]+)"[^>]*>([\s\S]*?)<\/a:schemeClr>/i)
    ?? fragment.match(/<a:schemeClr\b[^>]*\bval="([^"]+)"[^>]*/i);
  if (!schemeMatch?.[1]) {
    return undefined;
  }

  const baseColor = resolveThemeColor(schemeMatch[1], themePalette);
  if (!baseColor) {
    return undefined;
  }

  const transforms = schemeMatch[2] ?? "";
  let lightnessModifier = 1;
  let lightnessOffset = 0;
  for (const match of transforms.matchAll(/<a:(lumMod|lumOff|tint|shade)\b[^>]*\bval="(-?\d+(?:\.\d+)?)"/gi)) {
    const transform = match[1]?.toLowerCase();
    const rawValue = Number(match[2] ?? Number.NaN);
    if (!transform || !Number.isFinite(rawValue)) {
      continue;
    }
    if (transform === "lummod") {
      lightnessModifier *= rawValue / 100000;
    } else if (transform === "lumoff") {
      lightnessOffset += rawValue / 100000;
    } else if (transform === "tint") {
      lightnessOffset += (1 - lightnessOffset) * (rawValue / 100000);
    } else if (transform === "shade") {
      lightnessModifier *= rawValue / 100000;
    }
  }

  return applyLightnessTransform(baseColor, lightnessModifier, lightnessOffset) ?? undefined;
}

function readHexColorFromXmlFragment(
  fragment: string,
  preferLine = false,
  themePalette?: XlsxThemePalette | null
) {
  const source = preferLine
    ? fragment.match(/<a:ln\b[\s\S]*?<\/a:ln>/i)?.[0] ?? ""
    : fragment.match(/<a:solidFill\b[\s\S]*?<\/a:solidFill>/i)?.[0] ?? "";
  return resolveColorFromXmlFragment(source, themePalette);
}

type FallbackSeriesStyle = {
  color?: string;
  lineColor?: string;
};

function parseFallbackSeriesStylesFromChartXml(
  chartXml: string,
  themePalette?: XlsxThemePalette | null
): FallbackSeriesStyle[] {
  const seriesBlocks = chartXml.match(/<c:ser\b[\s\S]*?<\/c:ser>/gi) ?? [];
  if (seriesBlocks.length === 0) {
    return [];
  }

  return seriesBlocks.map((seriesBlock) => {
    const shapeBlock = seriesBlock.match(/<c:spPr\b[\s\S]*?<\/c:spPr>/i)?.[0] ?? "";
    return {
      color: readHexColorFromXmlFragment(shapeBlock, false, themePalette),
      lineColor: readHexColorFromXmlFragment(shapeBlock, true, themePalette)
    };
  });
}

function parseFallbackPointStylesFromChartXml(
  chartXml: string,
  themePalette?: XlsxThemePalette | null
): XlsxChartPointStyle[][] {
  const chartDocument = parseXml(chartXml);
  if (chartDocument) {
    const parsedSeriesStyles = getLocalDescendants(chartDocument, "ser").map((seriesNode) => {
      const styles: XlsxChartPointStyle[] = [];
      for (const dataPointNode of getLocalChildren(seriesNode, "dPt")) {
        const indexValue = readChartNumericAttribute(dataPointNode, "idx");
        if (indexValue === undefined) {
          continue;
        }
        const shapeProperties = getFirstLocalChild(dataPointNode, "spPr");
        const lineStyle = resolveChartLineStyle(shapeProperties, themePalette);
        styles.push({
          color: resolveChartFillColor(shapeProperties, themePalette) ?? undefined,
          explosion: readChartNumericAttribute(dataPointNode, "explosion"),
          index: indexValue,
          lineColor: lineStyle.color ?? undefined
        });
      }
      return styles;
    });
    if (parsedSeriesStyles.some((styles) => styles.length > 0)) {
      return parsedSeriesStyles;
    }
  }

  const seriesBlocks = chartXml.match(/<c:ser\b[\s\S]*?<\/c:ser>/gi) ?? [];
  if (seriesBlocks.length === 0) {
    return [];
  }

  return seriesBlocks.map((seriesBlock) => {
    const pointBlocks = seriesBlock.match(/<c:dPt\b[\s\S]*?<\/c:dPt>/gi) ?? [];
    if (pointBlocks.length === 0) {
      return [];
    }

    const styles: XlsxChartPointStyle[] = [];
    for (const pointBlock of pointBlocks) {
      const indexMatch = pointBlock.match(/<c:idx\b[^>]*\bval="(-?\d+)"/i);
      const index = indexMatch?.[1] ? Number(indexMatch[1]) : Number.NaN;
      if (!Number.isFinite(index)) {
        continue;
      }
      const explosionMatch = pointBlock.match(/<c:explosion\b[^>]*\bval="(-?\d+(?:\.\d+)?)"/i);
      const explosionValue = explosionMatch?.[1] ? Number(explosionMatch[1]) : Number.NaN;
      styles.push({
        color: readHexColorFromXmlFragment(pointBlock, false, themePalette),
        explosion: Number.isFinite(explosionValue) ? explosionValue : undefined,
        index,
        lineColor: readHexColorFromXmlFragment(pointBlock, true, themePalette)
      });
    }

    return styles;
  });
}

function parseNumericPointCacheFromXmlFragment(fragment: string) {
  const pointMatches = Array.from(fragment.matchAll(/<c:pt\b[^>]*\bidx="(-?\d+)"[^>]*>[\s\S]*?<c:v>([^<]*)<\/c:v>[\s\S]*?<\/c:pt>/gi));
  if (pointMatches.length === 0) {
    return [];
  }

  const explicitPointCountMatch = fragment.match(/<c:ptCount\b[^>]*\bval="(\d+)"/i);
  const explicitPointCount = explicitPointCountMatch?.[1] ? Number(explicitPointCountMatch[1]) : Number.NaN;
  const maxIndex = pointMatches.reduce((max, match) => {
    const current = Number(match[1] ?? Number.NaN);
    return Number.isFinite(current) ? Math.max(max, current) : max;
  }, -1);
  const pointCount = Math.max(
    pointMatches.length,
    Number.isFinite(explicitPointCount) ? explicitPointCount : 0,
    maxIndex + 1
  );
  const values = Array.from({ length: pointCount }, () => null as number | null);

  for (const match of pointMatches) {
    const index = Number(match[1] ?? Number.NaN);
    const rawValue = (match[2] ?? "").trim();
    const numericValue = Number(rawValue);
    if (!Number.isFinite(index) || index < 0 || !Number.isFinite(numericValue)) {
      continue;
    }
    values[index] = numericValue;
  }

  return values;
}

function parseFallbackBubbleSizesFromChartXml(chartXml: string): Array<Array<number | null>> {
  const seriesBlocks = chartXml.match(/<c:ser\b[\s\S]*?<\/c:ser>/gi) ?? [];
  if (seriesBlocks.length === 0) {
    return [];
  }

  return seriesBlocks.map((seriesBlock) => {
    const bubbleSizeBlock = seriesBlock.match(/<c:bubbleSize\b[\s\S]*?<\/c:bubbleSize>/i)?.[0] ?? "";
    if (!bubbleSizeBlock) {
      return [];
    }

    return parseNumericPointCacheFromXmlFragment(bubbleSizeBlock);
  });
}

function findPrimaryChartTypeNode(plotAreaNode: Element | null) {
  if (!plotAreaNode) {
    return null;
  }

  for (const localName of PRIMARY_CHART_TYPE_LOCAL_NAMES) {
    const node = getLocalChildren(plotAreaNode, localName)[0];
    if (node) {
      return node;
    }
  }

  return null;
}

function resolveScatterChartType(scatterStyle: string | null | undefined) {
  switch (scatterStyle) {
    case "line":
    case "lineMarker":
      return "ScatterLines";
    case "smooth":
    case "smoothMarker":
      return "ScatterSmooth";
    default:
      return "Scatter";
  }
}

function parseHexColor(color: string): [number, number, number] | null {
  const normalized = normalizeHexColor(color);
  if (!normalized) {
    return null;
  }
  const match = /^#([0-9a-f]{6})$/.exec(normalized);
  if (!match) {
    return null;
  }
  return [
    Number.parseInt(match[1].slice(0, 2), 16),
    Number.parseInt(match[1].slice(2, 4), 16),
    Number.parseInt(match[1].slice(4, 6), 16)
  ];
}

function rgbToHsl(red: number, green: number, blue: number): [number, number, number] {
  const normalizedRed = red / 255;
  const normalizedGreen = green / 255;
  const normalizedBlue = blue / 255;
  const max = Math.max(normalizedRed, normalizedGreen, normalizedBlue);
  const min = Math.min(normalizedRed, normalizedGreen, normalizedBlue);
  const lightness = (max + min) / 2;

  if (max === min) {
    return [0, 0, lightness];
  }

  const delta = max - min;
  const saturation = lightness > 0.5 ? delta / (2 - max - min) : delta / (max + min);
  let hue = 0;

  switch (max) {
    case normalizedRed:
      hue = (normalizedGreen - normalizedBlue) / delta + (normalizedGreen < normalizedBlue ? 6 : 0);
      break;
    case normalizedGreen:
      hue = (normalizedBlue - normalizedRed) / delta + 2;
      break;
    default:
      hue = (normalizedRed - normalizedGreen) / delta + 4;
      break;
  }

  return [hue / 6, saturation, lightness];
}

function hueToRgb(p: number, q: number, t: number) {
  let nextT = t;
  if (nextT < 0) {
    nextT += 1;
  }
  if (nextT > 1) {
    nextT -= 1;
  }
  if (nextT < 1 / 6) {
    return p + (q - p) * 6 * nextT;
  }
  if (nextT < 1 / 2) {
    return q;
  }
  if (nextT < 2 / 3) {
    return p + (q - p) * (2 / 3 - nextT) * 6;
  }
  return p;
}

function hslToRgb(hue: number, saturation: number, lightness: number): [number, number, number] {
  if (saturation === 0) {
    const gray = Math.round(lightness * 255);
    return [gray, gray, gray];
  }

  const q = lightness < 0.5 ? lightness * (1 + saturation) : lightness + saturation - lightness * saturation;
  const p = 2 * lightness - q;

  return [
    Math.round(hueToRgb(p, q, hue + 1 / 3) * 255),
    Math.round(hueToRgb(p, q, hue) * 255),
    Math.round(hueToRgb(p, q, hue - 1 / 3) * 255)
  ];
}

function rgbToHex(red: number, green: number, blue: number) {
  return `#${[red, green, blue]
    .map((channel) => Math.max(0, Math.min(255, Math.round(channel))).toString(16).padStart(2, "0"))
    .join("")}`;
}

function applyLightnessTransform(baseColor: string, modifier = 1, offset = 0) {
  const rgb = parseHexColor(baseColor);
  if (!rgb) {
    return normalizeHexColor(baseColor);
  }

  const [hue, saturation, lightness] = rgbToHsl(rgb[0], rgb[1], rgb[2]);
  const nextLightness = clampUnitInterval(lightness * modifier + offset);
  const [nextRed, nextGreen, nextBlue] = hslToRgb(hue, saturation, nextLightness);
  return rgbToHex(nextRed, nextGreen, nextBlue);
}

function resolveThemeColor(name: string | null, themePalette?: XlsxThemePalette | null) {
  if (!name) {
    return null;
  }
  const index = THEME_COLOR_INDEX_BY_NAME[name];
  return index === undefined ? null : themePalette?.colorsByIndex[index] ?? null;
}

function resolveThemeTypeface(typeface: string | null, themePalette?: XlsxThemePalette | null) {
  if (!typeface) {
    return null;
  }
  if (typeface === "+mn-lt" || typeface === "+mn-ea" || typeface === "+mn-cs") {
    return themePalette?.minorLatinFont ?? null;
  }
  if (typeface === "+mj-lt" || typeface === "+mj-ea" || typeface === "+mj-cs") {
    return themePalette?.majorLatinFont ?? null;
  }
  return typeface;
}

function readChartTextTypeface(textPropertiesNode: Element | null, themePalette?: XlsxThemePalette | null) {
  if (!textPropertiesNode) {
    return null;
  }
  const defaultRunProperties = getFirstLocalDescendant(textPropertiesNode, "defRPr")
    ?? getFirstLocalDescendant(textPropertiesNode, "rPr");
  if (!defaultRunProperties) {
    return null;
  }
  const typeface = getFirstLocalChild(defaultRunProperties, "latin")?.getAttribute("typeface")
    ?? getFirstLocalChild(defaultRunProperties, "ea")?.getAttribute("typeface")
    ?? getFirstLocalChild(defaultRunProperties, "cs")?.getAttribute("typeface")
    ?? null;
  const resolved = resolveThemeTypeface(typeface, themePalette)?.trim() ?? "";
  return resolved.length > 0 ? resolved : null;
}

function resolveChartColorNode(node: Element | null, themePalette?: XlsxThemePalette | null): string | null {
  if (!node) {
    return null;
  }

  let baseColor: string | null = null;
  if (node.localName === "srgbClr") {
    baseColor = normalizeHexColor(`#${node.getAttribute("val") ?? ""}`);
  } else if (node.localName === "schemeClr") {
    baseColor = resolveThemeColor(node.getAttribute("val"), themePalette);
  } else if (node.localName === "sysClr") {
    baseColor = normalizeHexColor(`#${node.getAttribute("lastClr") ?? ""}`);
  }

  if (!baseColor) {
    return null;
  }

  let lightnessModifier = 1;
  let lightnessOffset = 0;
  for (const transformNode of Array.from(node.childNodes).filter(isElementNode)) {
    const rawValue = Number(transformNode.getAttribute("val") ?? Number.NaN);
    if (!Number.isFinite(rawValue)) {
      continue;
    }
    if (transformNode.localName === "lumMod") {
      lightnessModifier *= rawValue / 100000;
    } else if (transformNode.localName === "lumOff") {
      lightnessOffset += rawValue / 100000;
    } else if (transformNode.localName === "tint") {
      lightnessOffset += (1 - lightnessOffset) * (rawValue / 100000);
    } else if (transformNode.localName === "shade") {
      lightnessModifier *= rawValue / 100000;
    }
  }

  return applyLightnessTransform(baseColor, lightnessModifier, lightnessOffset);
}

function isChartColorElement(node: Element | null | undefined): node is Element {
  return Boolean(node && (node.localName === "schemeClr" || node.localName === "srgbClr" || node.localName === "sysClr"));
}

function findFirstChartColorElement(node: Element | null) {
  if (!node) {
    return null;
  }
  if (isChartColorElement(node)) {
    return node;
  }

  for (const localName of ["srgbClr", "schemeClr", "sysClr"]) {
    for (const candidate of getLocalDescendants(node, localName)) {
      if (isChartColorElement(candidate)) {
        return candidate;
      }
    }
  }

  return null;
}

function resolveChartFillColor(shapeNode: Element | null, themePalette?: XlsxThemePalette | null) {
  if (!shapeNode || getFirstLocalChild(shapeNode, "noFill")) {
    return null;
  }
  const solidFill = getFirstLocalChild(shapeNode, "solidFill");
  if (solidFill) {
    const colorNode = findFirstChartColorElement(Array.from(solidFill.childNodes).find(isElementNode) ?? null);
    return resolveChartColorNode(colorNode, themePalette);
  }

  const gradientFill = getFirstLocalChild(shapeNode, "gradFill");
  const gradientStops = gradientFill
    ? getLocalDescendants(gradientFill, "gs")
        .map((stopNode) => ({
          colorNode: Array.from(stopNode.childNodes).find(isElementNode) ?? null,
          position: Number(stopNode.getAttribute("pos") ?? Number.NaN)
        }))
        .filter((stop) => Boolean(stop.colorNode))
    : [];
  if (gradientStops.length === 0) {
    return null;
  }

  gradientStops.sort((left, right) => {
    const leftPos = Number.isFinite(left.position) ? left.position : 0;
    const rightPos = Number.isFinite(right.position) ? right.position : 0;
    return leftPos - rightPos;
  });
  const midpointStop = gradientStops.find((stop) => Number.isFinite(stop.position) && stop.position >= 50000)
    ?? gradientStops[Math.floor(gradientStops.length / 2)]
    ?? gradientStops[0];
  return resolveChartColorNode(midpointStop.colorNode, themePalette);
}

function resolveChartLineStyle(shapeNode: Element | null, themePalette?: XlsxThemePalette | null) {
  const lineNode = shapeNode?.localName === "ln" ? shapeNode : (shapeNode ? getFirstLocalChild(shapeNode, "ln") : null);
  if (!lineNode) {
    return { color: null, hidden: false, widthPx: undefined };
  }
  if (getFirstLocalChild(lineNode, "noFill")) {
    return { color: null, hidden: true, widthPx: undefined };
  }

  const solidFill = getFirstLocalChild(lineNode, "solidFill");
  const colorNode = solidFill ? findFirstChartColorElement(Array.from(solidFill.childNodes).find(isElementNode) ?? null) : null;
  const widthValue = Number(lineNode.getAttribute("w") ?? Number.NaN);
  return {
    color: resolveChartColorNode(colorNode, themePalette),
    hidden: false,
    widthPx: Number.isFinite(widthValue) ? Math.max(1, widthValue / EMU_PER_PIXEL) : undefined
  };
}

function normalizeLegend(raw: unknown): XlsxChartLegend | null {
  if (!raw || typeof raw !== "object") {
    return null;
  }
  const legend = raw as Record<string, unknown>;
  return {
    overlay: typeof legend.overlay === "boolean" ? legend.overlay : undefined,
    position: typeof legend.position === "string" ? legend.position : undefined,
    raw: legend
  };
}

function normalizeLegendPosition(position: string | undefined) {
  if (!position) {
    return undefined;
  }
  switch (position) {
    case "bottom":
      return "b";
    case "left":
      return "l";
    case "right":
      return "r";
    case "top":
      return "t";
    default:
      return position;
  }
}

function readChartNumericAttribute(parent: Element | null, localName: string) {
  const node = parent ? getFirstLocalChild(parent, localName) : null;
  const value = Number(node?.getAttribute("val") ?? Number.NaN);
  return Number.isFinite(value) ? value : undefined;
}

function readChartBooleanAttribute(parent: Element | null, localName: string) {
  const node = parent ? getFirstLocalChild(parent, localName) : null;
  if (!node) {
    return undefined;
  }
  const rawValue = node.getAttribute("val");
  if (rawValue == null) {
    return true;
  }
  if (rawValue === "1" || rawValue === "true") {
    return true;
  }
  if (rawValue === "0" || rawValue === "false") {
    return false;
  }
  return undefined;
}

function readChartLabelFontSizePt(textPropertiesNode: Element | null) {
  if (!textPropertiesNode) {
    return undefined;
  }
  const runPropertiesNode = getFirstLocalDescendant(textPropertiesNode, "defRPr")
    ?? getFirstLocalDescendant(textPropertiesNode, "rPr");
  const rawSize = Number(runPropertiesNode?.getAttribute("sz") ?? Number.NaN);
  if (!Number.isFinite(rawSize) || rawSize <= 0) {
    return undefined;
  }
  return rawSize / 100;
}

function parseChartPointDataLabelsFromXml(labelsNode: Element): XlsxChartPointDataLabel[] {
  const fallbackFontSizePt = readChartLabelFontSizePt(getFirstLocalChild(labelsNode, "txPr"));
  const labels: XlsxChartPointDataLabel[] = [];
  for (const pointLabelNode of getLocalChildren(labelsNode, "dLbl")) {
    const index = readChartNumericAttribute(pointLabelNode, "idx");
    if (typeof index !== "number" || !Number.isFinite(index)) {
      continue;
    }

    const layoutNode = getFirstLocalChild(pointLabelNode, "layout");
    const manualLayoutNode = layoutNode ? getFirstLocalChild(layoutNode, "manualLayout") : null;
    labels.push({
      deleted: readChartBooleanAttribute(pointLabelNode, "delete"),
      fontSizePt: readChartLabelFontSizePt(getFirstLocalChild(pointLabelNode, "txPr")) ?? fallbackFontSizePt,
      index,
      showBubbleSize: readChartBooleanAttribute(pointLabelNode, "showBubbleSize"),
      showCategoryName: readChartBooleanAttribute(pointLabelNode, "showCatName"),
      showPercent: readChartBooleanAttribute(pointLabelNode, "showPercent"),
      showSeriesName: readChartBooleanAttribute(pointLabelNode, "showSerName"),
      showValue: readChartBooleanAttribute(pointLabelNode, "showVal"),
      x: readChartNumericAttribute(manualLayoutNode, "x"),
      y: readChartNumericAttribute(manualLayoutNode, "y")
    });
  }
  return labels;
}

function parseChartDataLabelsFromXml(labelsNode: Element | null): XlsxChartDataLabels | null {
  if (!labelsNode) {
    return null;
  }

  const pointLabels = parseChartPointDataLabelsFromXml(labelsNode);
  const labels: XlsxChartDataLabels = {
    pointLabels: pointLabels.length > 0 ? pointLabels : undefined,
    raw: {},
    showBubbleSize: readChartBooleanAttribute(labelsNode, "showBubbleSize"),
    showCategoryName: readChartBooleanAttribute(labelsNode, "showCatName"),
    showLegendKey: readChartBooleanAttribute(labelsNode, "showLegendKey"),
    showPercent: readChartBooleanAttribute(labelsNode, "showPercent"),
    showSeriesName: readChartBooleanAttribute(labelsNode, "showSerName"),
    showValue: readChartBooleanAttribute(labelsNode, "showVal")
  };
  const hasValue = (
    labels.showBubbleSize !== undefined
    || labels.showCategoryName !== undefined
    || labels.showLegendKey !== undefined
    || labels.showPercent !== undefined
    || (labels.pointLabels?.length ?? 0) > 0
    || labels.showSeriesName !== undefined
    || labels.showValue !== undefined
  );
  return hasValue ? labels : null;
}

function readChartRelationships(
  archive: Record<string, Uint8Array>,
  chartPath: string
) {
  const relsPath = normalizeArchivePath(`${dirname(chartPath)}/_rels/${chartPath.split("/").pop()}.rels`);
  const relsXml = readArchiveText(archive, relsPath);
  if (!relsXml) {
    return new Map<string, string>();
  }

  const relsDocument = parseXml(relsXml);
  if (!relsDocument) {
    return new Map<string, string>();
  }

  const relationships = new Map<string, string>();
  for (const relationshipNode of getLocalDescendants(relsDocument, "Relationship")) {
    const type = relationshipNode.getAttribute("Type");
    const target = relationshipNode.getAttribute("Target");
    if (!type || !target || relationshipNode.getAttribute("TargetMode") === "External") {
      continue;
    }
    relationships.set(type, resolveRelationshipPath(relsPath, target));
  }

  return relationships;
}

function readChartImages(archive: Record<string, Uint8Array>, chartPath: string | undefined) {
  if (!chartPath || typeof btoa !== "function") return undefined;
  const relsPath = normalizeArchivePath(`${dirname(chartPath)}/_rels/${chartPath.split("/").pop()}.rels`);
  const document = parseXml(readArchiveText(archive, relsPath) ?? "");
  const images: Record<string, string> = Object.create(null);
  for (const relationship of getLocalDescendants(document, "Relationship")) {
    const id = relationship.getAttribute("Id");
    const target = relationship.getAttribute("Target");
    if (!id || !target || relationship.getAttribute("TargetMode") === "External"
      || !relationship.getAttribute("Type")?.endsWith("/image")) continue;
    const bytes = archive[resolveRelationshipPath(relsPath, target)];
    if (!bytes?.length || bytes.length > 72 * 1024 * 1024) continue;
    const signature = String.fromCharCode(...bytes.subarray(0, 12));
    const mime = bytes[0] === 137 && signature.slice(1, 4) === "PNG" ? "image/png"
      : bytes[0] === 255 && bytes[1] === 216 && bytes[2] === 255 ? "image/jpeg"
      : signature.startsWith("GIF87a") || signature.startsWith("GIF89a") ? "image/gif"
      : signature.startsWith("RIFF") && signature.slice(8, 12) === "WEBP" ? "image/webp"
      : signature.startsWith("BM") ? "image/bmp"
      : signature.startsWith("II*\0") || signature.startsWith("MM\0*") ? "image/tiff" : null;
    if (!mime) continue;
    const chunks: string[] = [];
    for (let index = 0; index < bytes.length; index += 0x8000) {
      chunks.push(String.fromCharCode(...bytes.subarray(index, index + 0x8000)));
    }
    images[id] = `data:${mime};base64,${btoa(chunks.join(""))}`;
  }
  return Object.keys(images).length > 0 ? images : undefined;
}

function readChartDrawings(archive: Record<string, Uint8Array>, chartPath: string | undefined): XlsxChartRenderSource["drawings"] {
  if (!chartPath) return undefined;
  const relsPath = normalizeArchivePath(`${dirname(chartPath)}/_rels/${chartPath.split("/").pop()}.rels`);
  const document = parseXml(readArchiveText(archive, relsPath) ?? "");
  const drawings: NonNullable<XlsxChartRenderSource["drawings"]> = Object.create(null);
  for (const relationship of getLocalDescendants(document, "Relationship")) {
    const id = relationship.getAttribute("Id");
    const target = relationship.getAttribute("Target");
    if (!id || !target || relationship.getAttribute("TargetMode") === "External"
      || !relationship.getAttribute("Type")?.endsWith("/chartUserShapes")) continue;
    const path = resolveRelationshipPath(relsPath, target);
    if (!archive[path]?.length || archive[path].length > 8 * 1024 * 1024) continue;
    const xml = readArchiveText(archive, path);
    if (xml) drawings[id] = { xml, images: readChartImages(archive, path) };
  }
  return Object.keys(drawings).length ? drawings : undefined;
}

function readChartColorPalette(
  archive: Record<string, Uint8Array>,
  colorStylePath: string | null | undefined,
  themePalette?: XlsxThemePalette | null
) {
  const colorStyleXml = readArchiveText(archive, colorStylePath);
  if (!colorStyleXml) {
    return [];
  }

  const colorStyleDocument = parseXml(colorStyleXml);
  if (!colorStyleDocument?.documentElement) {
    return [];
  }

  return Array.from(colorStyleDocument.documentElement.childNodes)
    .filter((child): child is Element => isElementNode(child) && child.localName !== "variation")
    .map((child) => (
      resolveChartColorNode(child, themePalette)
      ?? resolveChartColorNode(findFirstChartColorElement(child), themePalette)
    ))
    .filter((color): color is string => typeof color === "string");
}

function readChartStyleAppearance(
  archive: Record<string, Uint8Array>,
  stylePath: string | null | undefined,
  themePalette?: XlsxThemePalette | null
): ChartStyleAppearance {
  const styleXml = readArchiveText(archive, stylePath);
  if (!styleXml) {
    return {};
  }

  const styleDocument = parseXml(styleXml);
  if (!styleDocument) {
    return {};
  }

  const dataPointNode = getFirstLocalDescendant(styleDocument, "dataPoint");
  const fillRefNode = dataPointNode ? getFirstLocalChild(dataPointNode, "fillRef") : null;
  const index = Number(fillRefNode?.getAttribute("idx") ?? Number.NaN);
  const chartAreaNode = getFirstLocalDescendant(styleDocument, "chartArea");
  const chartAreaShapeProperties = chartAreaNode ? getFirstLocalChild(chartAreaNode, "spPr") : null;
  const chartAreaFontRef = chartAreaNode ? getFirstLocalChild(chartAreaNode, "fontRef") : null;
  const chartAreaFontColor = chartAreaFontRef
    ? resolveChartColorNode(Array.from(chartAreaFontRef.childNodes).find(isElementNode) ?? null, themePalette)
    : null;
  const titleNode = getFirstLocalDescendant(styleDocument, "title");
  const titleFontRef = titleNode ? getFirstLocalChild(titleNode, "fontRef") : null;
  const titleColor = titleFontRef
    ? resolveChartColorNode(Array.from(titleFontRef.childNodes).find(isElementNode) ?? null, themePalette)
    : null;
  const axisStyleNode = getFirstLocalDescendant(styleDocument, "categoryAxis")
    ?? getFirstLocalDescendant(styleDocument, "valueAxis");
  const axisShapeProperties = axisStyleNode ? getFirstLocalChild(axisStyleNode, "spPr") : null;
  const axisFontRef = axisStyleNode ? getFirstLocalChild(axisStyleNode, "fontRef") : null;
  const chartAreaNoFill = chartAreaShapeProperties ? getFirstLocalChild(chartAreaShapeProperties, "noFill") != null : false;

  return {
    axisLabelColor: axisFontRef
      ? resolveChartColorNode(Array.from(axisFontRef.childNodes).find(isElementNode) ?? null, themePalette) ?? undefined
      : undefined,
    axisLineColor: resolveChartLineStyle(axisShapeProperties, themePalette).color ?? undefined,
    chartAreaBorderColor: resolveChartLineStyle(chartAreaShapeProperties, themePalette).color ?? undefined,
    chartAreaFillColor: resolveChartFillColor(chartAreaShapeProperties, themePalette) ?? undefined,
    chartAreaNoFill,
    paletteOffset: Number.isFinite(index) ? index : undefined,
    textColor: chartAreaFontColor ?? undefined,
    titleColor: titleColor ?? chartAreaFontColor ?? undefined
  };
}

function buildThemeSeriesPalette(themePalette?: XlsxThemePalette | null) {
  const themeColors = [4, 5, 6, 7, 8, 9]
    .map((index) => themePalette?.colorsByIndex[index] ?? null)
    .filter((color): color is string => Boolean(color));
  return themeColors.length > 0 ? themeColors : SERIES_COLORS;
}

function applyBuiltinSurfaceDefaults(chart: XlsxChart, themePalette?: XlsxThemePalette | null) {
  if (chart.chartType !== "Surface") {
    return;
  }

  const builtin = chart.raw?.hasCustomChartColorStyle !== true ? getBuiltinChartSurfaceStyle(chart.chartStyleId) : undefined;
  const colors = themePalette?.colorsByIndex ?? {};
  const wallFill = resolveBuiltinChartColor(builtin?.wall.fill, colors) ?? (chart.wireframe ? "#d0d0d0" : "#d9d9df");
  const floorFill = resolveBuiltinChartColor(builtin?.floor.fill, colors) ?? wallFill;
  const gridlineColor = resolveBuiltinChartColor(builtin?.majorGridline, colors);
  for (const axis of [chart.categoryAxis, chart.valueAxis, chart.seriesAxis]) {
    if (axis && !axis.majorGridlineColor) axis.majorGridlineColor = gridlineColor;
  }
  const wallLine = chart.wireframe ? "#a6a6a6" : "#a8adb7";
  const previousDefaults = chart.raw?.builtinSurfaceDefaults as Record<string, { fillColor?: string; lineColor?: string }> | undefined;
  const nextDefaults: Record<string, { fillColor?: string; lineColor?: string }> = {};
  for (const key of ["floor", "sideWall", "backWall"] as const) {
    const wall = chart[key] ?? {};
    const previous = previousDefaults?.[key];
    const fillIsDefault = wall.fillColor === undefined || wall.fillColor === previous?.fillColor;
    const lineIsDefault = wall.lineColor === undefined || wall.lineColor === previous?.lineColor;
    const fillColor = fillIsDefault ? (key === "floor" ? floorFill : wallFill) : wall.fillColor;
    const lineColor = lineIsDefault ? wallLine : wall.lineColor;
    chart[key] = { ...wall, fillColor, lineColor };
    nextDefaults[key] = {
      fillColor: fillIsDefault ? fillColor : undefined,
      lineColor: lineIsDefault ? lineColor : undefined
    };
  }
  chart.raw = { ...chart.raw, builtinSurfaceDefaults: nextDefaults };
  if (!chart.surfaceMaterial && chart.wireframe !== true) {
    chart.surfaceMaterial = "matte";
  }
}

function applyBuiltinChartDefaults(chart: XlsxChart, themePalette?: XlsxThemePalette | null) {
  const darkBuiltInStyle = typeof chart.chartStyleId === "number" && chart.chartStyleId >= 140 && chart.chartStyleId < 150;
  const textColor = themePalette?.colorsByIndex[1] ?? themePalette?.colorsByIndex[3] ?? null;
  const minorTypeface = themePalette?.minorLatinFont?.trim() || undefined;
  const derivedAxisColor = textColor ? applyLightnessTransform(textColor, 0.35, 0.55) : null;
  const derivedBorderColor = textColor
    ? applyLightnessTransform(textColor, chart.is3d ? 0.28 : 0.22, chart.is3d ? 0.6 : 0.7)
    : null;
  if (darkBuiltInStyle) {
    chart.chartAreaFillColor = chart.chartAreaFillColor ?? "#1f1f1f";
    chart.chartAreaBorderColor = chart.chartAreaBorderColor ?? "#1f1f1f";
    chart.textColor = chart.textColor ?? "#f5f5f5";
    chart.titleColor = chart.titleColor ?? "#f5f5f5";
    chart.axisLabelColor = chart.axisLabelColor ?? "#d9d9d9";
    chart.axisLineColor = chart.axisLineColor ?? "#8c8c8c";
  }
  chart.chartAreaBorderColor = chart.chartAreaBorderColor ?? derivedBorderColor ?? undefined;
  chart.textColor = chart.textColor ?? textColor ?? undefined;
  chart.titleColor = chart.titleColor ?? textColor ?? undefined;
  chart.axisLabelColor = chart.axisLabelColor ?? derivedAxisColor ?? textColor ?? undefined;
  chart.axisLineColor = chart.axisLineColor ?? derivedAxisColor ?? textColor ?? undefined;
  chart.fontFamily = chart.fontFamily ?? minorTypeface;
  chart.titleFontFamily = chart.titleFontFamily ?? chart.fontFamily ?? minorTypeface;

  const themeColors = themePalette?.colorsByIndex;
  const useBuiltin = chart.raw?.hasCustomChartColorStyle !== true && themeColors && getBuiltinChartColor(chart.chartStyleId, 0, 1) !== undefined;
  const colorCount = Math.max(1, chart.series.length, chart.typeGroups?.reduce((total, group) => total + group.series.length, 0) ?? 0);
  const seriesPalette = useBuiltin && chart.chartType !== "Surface"
    ? Array.from({ length: colorCount }, (_, index) => resolveBuiltinChartColor(getBuiltinChartColor(chart.chartStyleId, index, colorCount), themeColors) ?? SERIES_COLORS[index % SERIES_COLORS.length])
    : chart.chartColorPalette?.length ? chart.chartColorPalette : buildThemeSeriesPalette(themePalette);
  chart.chartColorPalette = seriesPalette;
  chart.raw = { ...chart.raw, builtinThemeColors: useBuiltin ? themeColors : undefined };

  const applySeriesDefaults = (series: XlsxChartSeries, index: number) => {
    const fallbackColor = seriesPalette[index % seriesPalette.length];
    const properties = series.shapeProperties ?? {};
    const previous = properties.builtinDefaultColors as Partial<Record<"color" | "lineColor" | "markerColor" | "markerLineColor", string>> | undefined;
    const generated: Partial<Record<"color" | "lineColor" | "markerColor" | "markerLineColor", string>> = {};
    const resolveColor = (key: keyof typeof generated, explicit: unknown, fallback: string | undefined) => {
      const value = series[key];
      if (!explicit && (value == null || value === previous?.[key] || ((key === "color" || key === "lineColor") && useBuiltin && chart.raw?.xmlChartType))) {
        generated[key] = fallback;
        return fallback;
      }
      return value ?? fallback;
    };
    const explicitFill = properties.xmlFillColor ?? properties.solidFillHex ?? properties.xmlFillHidden;
    const explicitLine = properties.xmlLineColor ?? properties.lineColorHex ?? properties.xmlLineHidden;
    const color = explicitFill
      ? series.color ?? series.lineColor ?? fallbackColor
      : explicitLine
        ? series.lineColor ?? series.color ?? fallbackColor
        : resolveColor("color", false, fallbackColor);
    const lineColor = explicitLine
      ? series.lineColor ?? color
      : explicitFill
        ? color
        : resolveColor("lineColor", false, color ?? fallbackColor);
    const markerColor = resolveColor("markerColor", properties.xmlMarkerFillColor ?? properties.xmlMarkerFillHidden, color ?? lineColor ?? fallbackColor);
    const markerLineColor = resolveColor("markerLineColor", properties.xmlMarkerLineColor ?? properties.xmlMarkerLineHidden, lineColor ?? color ?? fallbackColor);
    return {
      ...series,
      color,
      lineColor,
      markerColor,
      markerLineColor,
      shapeProperties: { ...properties, builtinDefaultColors: generated }
    };
  };
  chart.series = chart.series.map(applySeriesDefaults);
  const canonicalSeries = chart.id.startsWith("chart-ex-") ? null : new Map(chart.series.map((series) => [series.id, series]));
  let groupSeriesOffset = 0;
  chart.typeGroups = chart.typeGroups?.map((group) => {
    const series = group.series.map((entry, index) => canonicalSeries?.get(entry.id) ?? applySeriesDefaults(entry, groupSeriesOffset + index));
    groupSeriesOffset += group.series.length;
    return { ...group, series };
  });
  applyBuiltinSurfaceDefaults(chart, themePalette);
}

function parseChartPointStyles(seriesNode: Element, themePalette?: XlsxThemePalette | null): XlsxChartPointStyle[] {
  const pointStyles: XlsxChartPointStyle[] = [];

  for (const dataPointNode of getLocalChildren(seriesNode, "dPt")) {
    const indexValue = readChartNumericAttribute(dataPointNode, "idx");
    if (indexValue === undefined) {
      continue;
    }
    const shapeProperties = getFirstLocalChild(dataPointNode, "spPr");
    const lineStyle = resolveChartLineStyle(shapeProperties, themePalette);
    pointStyles.push({
      color: resolveChartFillColor(shapeProperties, themePalette) ?? undefined,
      explosion: readChartNumericAttribute(dataPointNode, "explosion"),
      index: indexValue,
      lineColor: lineStyle.color ?? undefined
    });
  }

  return pointStyles;
}

function parseInvertNegativeStyle(seriesNode: Element, themePalette?: XlsxThemePalette | null) {
  const invertNode = getFirstLocalDescendant(seriesNode, "invertSolidFillFmt");
  const shapeProperties = invertNode ? getFirstLocalChild(invertNode, "spPr") : null;
  if (!shapeProperties) {
    return {
      color: undefined,
      lineColor: undefined
    };
  }

  const lineStyle = resolveChartLineStyle(shapeProperties, themePalette);
  return {
    color: resolveChartFillColor(shapeProperties, themePalette) ?? undefined,
    lineColor: lineStyle.color ?? undefined
  };
}

function parseChartCacheValues(
  parentNode: Element | null,
  cacheName: "numCache" | "strCache",
  mode: "category" | "value"
): Array<number | string | null> | null {
  if (!parentNode) {
    return null;
  }

  const referenceNode = getFirstLocalChild(parentNode, "numRef")
    ?? getFirstLocalChild(parentNode, "strRef")
    ?? parentNode;
  const cacheNode = getFirstLocalChild(referenceNode, cacheName)
    ?? getFirstLocalChild(parentNode, cacheName === "numCache" ? "numLit" : "strLit");
  if (!cacheNode) {
    return null;
  }

  const pointCount = readChartNumericAttribute(cacheNode, "ptCount");
  const pointNodes = getLocalChildren(cacheNode, "pt")
    .map((pointNode) => {
      const rawIndex = Number(pointNode.getAttribute("idx") ?? Number.NaN);
      return {
        index: Number.isFinite(rawIndex) ? rawIndex : 0,
        value: getFirstLocalChild(pointNode, "v")?.textContent ?? ""
      };
    })
    .sort((left, right) => left.index - right.index);

  if (pointNodes.length === 0) {
    return null;
  }

  const maxIndex = pointNodes.reduce((max, point) => Math.max(max, point.index), 0);
  const targetLength = Math.max(
    pointNodes.length,
    Number.isFinite(pointCount ?? Number.NaN) ? Number(pointCount) : 0,
    maxIndex + 1
  );
  const values = Array.from({ length: targetLength }, () => null as number | string | null);
  for (const point of pointNodes) {
    if (mode === "value") {
      values[point.index] = cellValueToNumber(point.value);
    } else {
      values[point.index] = point.value.length > 0 ? point.value : null;
    }
  }
  return values;
}

function parseChartHierarchyCategories(parentNode: Element | null) {
  const referenceNode = getFirstLocalChild(parentNode, "multiLvlStrRef");
  const cacheNode = getFirstLocalChild(referenceNode, "multiLvlStrCache");
  if (!cacheNode) return undefined;
  const pointCount = readChartNumericAttribute(cacheNode, "ptCount");
  const categories: Array<Array<{ level: number; label: string }>> = new Array(
    Number.isSafeInteger(pointCount) && pointCount! >= 0 && pointCount! <= 1_048_576 ? pointCount : 0
  );
  getLocalChildren(cacheNode, "lvl").forEach((levelNode, level) => {
    for (const point of getLocalChildren(levelNode, "pt")) {
      const index = Number(point.getAttribute("idx") ?? Number.NaN);
      if (!Number.isSafeInteger(index) || index < 0 || index > 1_048_575) continue;
      (categories[index] ??= []).push({ level, label: getFirstLocalChild(point, "v")?.textContent ?? "" });
    }
  });
  return categories;
}

function hydrateChartHierarchy(series: XlsxChartSeries, hierarchy: Array<Array<{ level: number; label: string }>>) {
  const formula = series.categoriesRef?.formula;
  if (!formula || series.raw?.unresolvedCategoriesReference) return hierarchy;
  const range = parseA1Range(splitSheetReference(formula)?.range ?? formula);
  if (!range) return hierarchy;
  const rows = range.end.row - range.start.row + 1;
  const columns = range.end.col - range.start.col + 1;
  const levels = hierarchy.reduce((count, point) => Math.max(count, ...point.map((entry) => entry.level + 1)), 0);
  const referenceValues = (series.raw?.chartCategoryReferenceValues as XlsxChartSeries["categories"] | undefined) ?? series.categories;
  if (referenceValues.length !== rows * columns || (levels !== columns && levels !== rows)) return hierarchy;
  const pointsByRow = levels === columns && (rows === series.values.length || rows === hierarchy.length);
  const pointsByColumn = levels === rows && (columns === series.values.length || columns === hierarchy.length);
  if (!pointsByRow && !pointsByColumn) return hierarchy;
  const previous = new Map<number, string>();
  return Array.from({ length: pointsByRow ? rows : columns }, (_, index) => {
    const cached = hierarchy[index] ?? [];
    const entries: Array<{ level: number; label: string }> = [];
    let changedParent = false;
    for (let level = levels - 1; level >= 0; level -= 1) {
      const offset = pointsByRow ? index * columns + columns - 1 - level : (rows - 1 - level) * columns + index;
      const value = referenceValues[offset];
      const explicit = cached.some(entry => entry.level === level);
      if (level > 0 && (value == null || value === "") && !explicit) continue;
      const label = String(value ?? "");
      if (level === 0 || explicit || changedParent || previous.get(level) !== label) {
        entries.push({ level, label });
        changedParent = true;
      }
      previous.set(level, label);
    }
    return entries.sort((a, b) => a.level - b.level);
  });
}

function buildEditedChartHierarchy(series: XlsxChartSeries) {
  const formula = series.categoriesRef?.formula;
  if (!formula || series.raw?.unresolvedCategoriesReference) return undefined;
  const range = parseA1Range(splitSheetReference(formula)?.range ?? formula);
  if (!range) return undefined;
  const rows = range.end.row - range.start.row + 1;
  const columns = range.end.col - range.start.col + 1;
  const values = series.raw?.chartCategoryReferenceValues as XlsxChartSeries["categories"] | undefined;
  if (!values || values.length !== rows * columns || rows < 2 || columns < 2) return undefined;
  const byRow = rows === series.values.length;
  if (!byRow && columns !== series.values.length) return undefined;
  const levelCount = byRow ? columns : rows;
  const previous = new Map<number, string>();
  return Array.from({ length: series.values.length }, (_, index) => {
    const entries: Array<{ level: number; label: string }> = [];
    let changedParent = false;
    for (let level = levelCount - 1; level >= 0; level -= 1) {
      const offset = byRow ? index * columns + columns - 1 - level : (rows - 1 - level) * columns + index;
      const value = values[offset];
      if (level > 0 && value == null) continue;
      const label = String(value ?? "");
      if (level === 0 || index === 0 || changedParent || previous.get(level) !== label) {
        entries.push({ level, label });
        changedParent = true;
      }
      previous.set(level, label);
    }
    return entries.sort((a, b) => a.level - b.level);
  });
}

function parseChartMultiLevelCacheValues(
  parentNode: Element | null,
  mode: "category" | "value"
): Array<number | string | null> | null {
  const hierarchy = parseChartHierarchyCategories(parentNode);
  if (!hierarchy?.length) return null;
  return Array.from({ length: hierarchy.length }, (_, index) => {
    const label = hierarchy[index]?.find((entry) => entry.level === 0)?.label;
    return mode === "value" ? cellValueToNumber(label) : label || null;
  });
}

function chartReferenceFromXml(parentNode: Element | null, mode: "category" | "value"): XlsxChartReference | null {
  if (!parentNode) return null;
  const formula = getFirstLocalDescendant(parentNode, "f")?.textContent ?? undefined;
  const values = parseChartCacheValues(parentNode, "numCache", mode)
    ?? parseChartCacheValues(parentNode, "strCache", mode)
    ?? parseChartMultiLevelCacheValues(parentNode, mode)
    ?? [];
  return { formula, values, refType: formula ? "formula" : mode === "value" ? "numbers" : "strings" };
}

type ChartReferenceLayout = {
  range: NonNullable<ReturnType<typeof parseA1Range>>;
  hiddenCells: number[];
  tableTotalCells: number[];
};
type ChartReferenceResolver = ((reference: XlsxChartReference | null, sheetIndex: number, mode: "category" | "value") => Array<number | string | null> | null)
  & {
    layout: (reference: XlsxChartReference | null, sheetIndex: number) => ChartReferenceLayout | null;
    external: (reference: XlsxChartReference | null, mode: "category" | "value") => Array<number | string | null> | null;
  };

function createArchiveChartReferenceResolver(archive: Record<string, Uint8Array>): ChartReferenceResolver {
  const documents = new Map<string, XMLDocument | null>();
  const read = (path: string) => {
    if (!documents.has(path)) documents.set(path, parseXml(readArchiveText(archive, path) ?? ""));
    return documents.get(path) ?? null;
  };
  const cellsByPath = new Map<string, Map<string, Element>>();
  let sharedStrings: string[] | undefined;
  const external = (reference: XlsxChartReference | null, mode: "category" | "value") => {
    const split = splitSheetReference(reference?.formula?.trim().replace(/^=/, "") ?? "");
    const link = /^\[(\d+)\](.+)$/.exec(split?.sheetName ?? "");
    const range = split ? parseA1Range(split.range) : null;
    if (!link || !range || Number(link[1]) < 1 || range.end.row >= 1_048_576 || range.end.col >= 16_384
      || (range.end.row - range.start.row + 1) * (range.end.col - range.start.col + 1) > 1_048_576) return null;
    const rootRelationships = getLocalDescendants(read("_rels/.rels"), "Relationship");
    const rootTarget = rootRelationships.find(node => node.getAttribute("Type")?.endsWith("/officeDocument"))?.getAttribute("Target");
    const workbookPath = rootTarget ? resolveRelationshipPath("workbook.xml", rootTarget) : "xl/workbook.xml";
    const workbookDocument = read(workbookPath);
    const referenceNode = getLocalDescendants(workbookDocument, "externalReference")[Number(link[1]) - 1];
    const id = referenceNode?.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id")
      ?? referenceNode?.getAttribute("r:id");
    const relsPath = `${dirname(workbookPath)}/_rels/${workbookPath.split("/").pop()}.rels`;
    const relationship = getLocalDescendants(read(relsPath), "Relationship").find(node => node.getAttribute("Id") === id
      && node.getAttribute("Type")?.endsWith("/externalLink") && node.getAttribute("TargetMode") !== "External");
    const target = relationship?.getAttribute("Target");
    if (!target) return null;
    const path = resolveRelationshipPath(relsPath, target);
    const book = getFirstLocalChild(read(path)?.documentElement ?? null, "externalBook");
    const names = getLocalChildren(getFirstLocalChild(book, "sheetNames"), "sheetName");
    const sheetId = names.findIndex(node => node.getAttribute("val")?.toLowerCase() === link[2].toLowerCase());
    if (sheetId < 0) return null;
    const sheet = getLocalChildren(getFirstLocalChild(book, "sheetDataSet"), "sheetData")
      .find(node => node.hasAttribute("sheetId") && Number(node.getAttribute("sheetId")) === sheetId);
    if (!sheet || ["1", "true"].includes(sheet.getAttribute("refreshError") ?? "")) return null;
    const key = `${path}#${sheetId}`;
    if (!cellsByPath.has(key)) cellsByPath.set(key, new Map(getLocalDescendants(sheet, "cell")
      .map(cell => [cell.getAttribute("r")?.replace(/\$/g, "").toUpperCase() ?? "", cell])));
    const cells = cellsByPath.get(key)!;
    const values: Array<number | string | null> = [];
    for (let row = range.start.row; row <= range.end.row; row += 1) {
      for (let col = range.start.col; col <= range.end.col; col += 1) {
        const cell = cells.get(`${formatA1Column(col)}${row + 1}`);
        const type = cell?.getAttribute("t") ?? "n";
        if (!["n", "str", "b", "e"].includes(type)) return null;
        const value = type === "e" ? null : getFirstLocalChild(cell, "v")?.textContent ?? null;
        values.push(mode === "value" ? cellValueToNumber(value) : value);
      }
    }
    return values;
  };
  const locate = (reference: XlsxChartReference | null, sheetIndex: number) => {
    if (!reference?.formula) return null;
    const rootRelationships = getLocalDescendants(read("_rels/.rels"), "Relationship");
    const rootTarget = rootRelationships.find((node) => node.getAttribute("Type")?.endsWith("/officeDocument"))?.getAttribute("Target");
    const workbookPath = rootTarget ? resolveRelationshipPath("workbook.xml", rootTarget) : "xl/workbook.xml";
    const workbookDocument = read(workbookPath);
    const sheetNodes = getLocalDescendants(workbookDocument, "sheet");
    let formula = reference.formula.replace(/^=/, "");
    for (let depth = 0; depth < 8 && !formula.includes("!") && !parseA1Range(formula); depth += 1) {
      const names = getLocalDescendants(workbookDocument, "definedName").filter((node) => node.getAttribute("name") === formula);
      const named = names.find((node) => node.getAttribute("localSheetId") === String(sheetIndex))
        ?? names.find((node) => !node.hasAttribute("localSheetId"));
      if (!named?.textContent || named.textContent === formula) return null;
      formula = named.textContent.replace(/^=/, "");
    }
    const split = splitSheetReference(formula);
    const range = parseA1Range(split?.range ?? formula);
    const sheet = split ? sheetNodes.find((node) => node.getAttribute("name") === split.sheetName) : sheetNodes[sheetIndex];
    if (!range || !sheet || range.end.row >= 1_048_576 || range.end.col >= 16_384) return null;
    const id = sheet.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id") ?? sheet.getAttribute("r:id");
    const relsPath = `${dirname(workbookPath)}/_rels/${workbookPath.split("/").pop()}.rels`;
    const relationships = getLocalDescendants(read(relsPath), "Relationship");
    const relationship = relationships.find((node) => node.getAttribute("Id") === id && node.getAttribute("TargetMode") !== "External");
    const target = relationship?.getAttribute("Target");
    if (!target) return null;
    const path = resolveRelationshipPath(relsPath, target);
    const document = read(path);
    if (!document) return null;
    return { range, path, document, relationships, relsPath, workbookPath };
  };
  const resolve = ((reference: XlsxChartReference | null, sheetIndex: number, mode: "category" | "value") => {
    if (!reference?.formula) return reference?.values ?? null;
    const cached = external(reference, mode);
    if (cached) return cached;
    const target = locate(reference, sheetIndex);
    if (!target) return null;
    const { range, path, document, relationships, relsPath, workbookPath } = target;
    if (!cellsByPath.has(path)) cellsByPath.set(path, new Map(getLocalDescendants(document, "c").map((cell) => [cell.getAttribute("r")?.toUpperCase() ?? "", cell])));
    const cells = cellsByPath.get(path)!;
    const values: Array<number | string | null> = [];
    for (let row = range.start.row; row <= range.end.row; row += 1) {
      for (let col = range.start.col; col <= range.end.col; col += 1) {
        const cell = cells.get(`${formatA1Column(col)}${row + 1}`);
        const type = cell?.getAttribute("t");
        let value: string | null = getFirstLocalChild(cell, "v")?.textContent ?? null;
        if (type === "s") {
          if (!sharedStrings) {
            const sharedTarget = relationships.find((node) => node.getAttribute("Type")?.endsWith("/sharedStrings"))?.getAttribute("Target");
            sharedStrings = getLocalDescendants(read(sharedTarget ? resolveRelationshipPath(relsPath, sharedTarget) : `${dirname(workbookPath)}/sharedStrings.xml`), "si")
              .map((item) => getLocalDescendants(item, "t").map((node) => node.textContent ?? "").join(""));
          }
          value = value == null ? null : sharedStrings[Number(value)] ?? null;
        } else if (type === "inlineStr") value = getLocalDescendants(cell, "t").map((node) => node.textContent ?? "").join("");
        else if (type === "e") value = null;
        values.push(mode === "value" ? cellValueToNumber(value) : value);
      }
    }
    return values;
  }) as ChartReferenceResolver;
  resolve.external = external;
  resolve.layout = (reference, sheetIndex) => {
    const target = locate(reference, sheetIndex);
    if (!target) return null;
    const { range, path, document } = target;
    const hiddenRows = new Set(getLocalDescendants(document, "row")
      .filter(node => node.getAttribute("hidden") === "1" || node.getAttribute("hidden") === "true")
      .map(node => Number(node.getAttribute("r")) - 1));
    const hiddenColumns = getLocalDescendants(document, "col")
      .filter(node => node.getAttribute("hidden") === "1" || node.getAttribute("hidden") === "true")
      .map(node => [Number(node.getAttribute("min")) - 1, Number(node.getAttribute("max")) - 1]);
    const sheetRelsPath = `${dirname(path)}/_rels/${path.split("/").pop()}.rels`;
    const totalRanges = getLocalDescendants(read(sheetRelsPath), "Relationship")
      .filter(node => node.getAttribute("Type")?.endsWith("/table") && node.getAttribute("TargetMode") !== "External")
      .flatMap(node => {
        const table = read(resolveRelationshipPath(sheetRelsPath, node.getAttribute("Target") ?? ""))?.documentElement;
        const tableRange = parseA1Range(table?.getAttribute("ref") ?? "");
        const totalCount = Number(table?.getAttribute("totalsRowCount") ?? 0);
        const headers = Number(table?.getAttribute("headerRowCount") ?? 1);
        if (!tableRange || totalCount <= 0 || range.start.col < tableRange.start.col || range.end.col > tableRange.end.col
          || range.start.row < tableRange.start.row + headers || range.end.row > tableRange.end.row) return [];
        const firstTotal = tableRange.end.row - totalCount + 1;
        return range.start.row < firstTotal && range.end.row >= firstTotal ? [firstTotal] : [];
      });
    const hiddenCells: number[] = [];
    const tableTotalCells: number[] = [];
    let index = 0;
    for (let row = range.start.row; row <= range.end.row; row += 1) {
      for (let col = range.start.col; col <= range.end.col; col += 1, index += 1) {
        if (hiddenRows.has(row) || hiddenColumns.some(([min, max]) => col >= min && col <= max)) hiddenCells.push(index);
        if (totalRanges.some(start => row >= start)) tableTotalCells.push(index);
      }
    }
    return { range, hiddenCells, tableTotalCells };
  };
  return resolve;
}

function referenceHiddenCells(workbook: Workbook, sheetIndex: number, reference: XlsxChartReference | null | undefined) {
  const { sheet, range } = resolveReferenceSheet(workbook, sheetIndex, reference?.formula);
  if (!sheet || !range) return undefined;
  const hidden: number[] = [];
  let index = 0;
  for (let row = range.start.row; row <= range.end.row; row += 1) {
    for (let col = range.start.col; col <= range.end.col; col += 1, index += 1) {
      if (sheet.isRowHidden(row) || sheet.isColumnHidden(col)) hidden.push(index);
    }
  }
  return hidden;
}

function hydrateChartReferenceCaches(document: XMLDocument, sheetIndex: number, resolve: ChartReferenceResolver, workbook?: Workbook) {
  for (const reference of [...getLocalDescendants(document, "numRef"), ...getLocalDescendants(document, "strRef")]) {
    const formula = getFirstLocalChild(reference, "f")?.textContent;
    if (!formula) continue;
    const numeric = reference.localName === "numRef";
    const source = { formula };
    const live = workbook ? resolveReferenceSheet(workbook, sheetIndex, formula) : null;
    const values = workbook && live?.sheet && live.range
      ? resolveReferenceValues(workbook, sheetIndex, source, numeric ? "value" : "category")
      : resolve(source, sheetIndex, numeric ? "value" : "category");
    if (!values) continue;
    const cache = ensureChild(reference, numeric ? "numCache" : "strCache");
    removeLocalChildren(cache, "pt");
    ensureChild(cache, "ptCount").setAttribute("val", String(values.length));
    values.forEach((value, index) => {
      if (value == null) return;
      const point = cache.ownerDocument.createElementNS(CHART_NS, "c:pt");
      point.setAttribute("idx", String(index));
      setLeafValue(point, "v", String(value));
      cache.appendChild(point);
    });
  }
  for (const reference of [...getLocalDescendants(document, "multiLvlStrRef"), ...getLocalDescendants(document, "numDim"), ...getLocalDescendants(document, "strDim")]) {
    const formula = getFirstLocalChild(reference, "f")?.textContent;
    if (!formula) continue;
    const numeric = reference.localName === "numDim";
    const multi = reference.localName === "multiLvlStrRef";
    const source = { formula };
    const live = workbook ? resolveReferenceSheet(workbook, sheetIndex, formula) : null;
    const range = live?.range ?? resolve.layout(source, sheetIndex)?.range;
    const values = workbook && live?.sheet && live.range
      ? resolveReferenceValues(workbook, sheetIndex, source, numeric ? "value" : "category")
      : resolve(source, sheetIndex, numeric ? "value" : "category");
    const cache = multi ? getFirstLocalChild(reference, "multiLvlStrCache") : reference;
    if (!cache || !range || !values) continue;
    const levels = getLocalChildren(cache, "lvl");
    const rows = range.end.row - range.start.row + 1;
    const columns = range.end.col - range.start.col + 1;
    if (!levels.length || values.length !== rows * columns) continue;
    const byRow = levels.length === columns;
    if (levels.length > 1 && !byRow && levels.length !== rows) continue;
    const count = levels.length === 1 ? values.length : byRow ? rows : columns;
    if (multi) ensureChild(cache, "ptCount").setAttribute("val", String(count));
    levels.forEach((level, levelIndex) => {
      const explicit = new Set(getLocalChildren(level, "pt").map(point => Number(point.getAttribute("idx"))));
      removeLocalChildren(level, "pt");
      if (!multi) level.setAttribute("ptCount", String(count));
      const dimension = multi ? levels.length - 1 - levelIndex : levelIndex;
      for (let index = 0; index < count; index++) {
        const offset = levels.length === 1 ? index : byRow ? index * columns + dimension : dimension * columns + index;
        const value = values[offset];
        if (value == null) continue;
        if (multi && levelIndex > 0 && index > 0 && !explicit.has(index)) {
          const unchanged = Array.from({ length: dimension + 1 }, (_, parent) => {
            const current = byRow ? index * columns + parent : parent * columns + index;
            const previous = byRow ? (index - 1) * columns + parent : parent * columns + index - 1;
            return values[current] === values[previous];
          }).every(Boolean);
          if (unchanged) continue;
        }
        const point = document.createElementNS(reference.namespaceURI, `${reference.prefix ?? (multi ? "c" : "cx")}:pt`);
        point.setAttribute("idx", String(index));
        if (multi) setLeafValue(point, "v", String(value));
        else point.textContent = String(value);
        level.appendChild(point);
      }
    });
  }
  for (const text of getLocalDescendants(document, "txData")) {
    const formula = getFirstLocalChild(text, "f")?.textContent;
    if (!formula) continue;
    const live = workbook ? resolveReferenceSheet(workbook, sheetIndex, formula) : null;
    const values = workbook && live?.sheet && live.range
      ? resolveReferenceValues(workbook, sheetIndex, { formula }, "category")
      : resolve({ formula }, sheetIndex, "category");
    if (!values?.length) continue;
    let value = getFirstLocalChild(text, "v");
    if (!value) { value = document.createElementNS(text.namespaceURI, `${text.prefix ?? "cx"}:v`); text.appendChild(value); }
    value.textContent = String(values[0] ?? "");
  }
}

function chartPointExclusions(chart: XlsxChart, series: XlsxChartSeries, resolve: ChartReferenceResolver, workbook?: Workbook) {
  const count = Math.max(series.values.length, series.categories.length, series.bubbleSizes?.length ?? 0);
  const excluded = new Set<number>();
  const references = [series.categoriesRef, series.valuesRef, series.bubbleSizeRef];
  const hiddenByFormula = series.raw?.chartReferenceHiddenCells as Record<string, number[]> | undefined;
  for (const reference of references) {
    const layout = resolve.layout(reference ?? null, chart.workbookSheetIndex);
    if (!layout) continue;
    const rows = layout.range.end.row - layout.range.start.row + 1;
    const columns = layout.range.end.col - layout.range.start.col + 1;
    const hidden = workbook ? referenceHiddenCells(workbook, chart.workbookSheetIndex, reference)
      : reference?.formula ? hiddenByFormula?.[reference.formula] : undefined;
    const cells = [...layout.tableTotalCells, ...(chart.plotVisibleOnly !== false ? hidden ?? layout.hiddenCells : [])];
    for (const cell of cells) {
      const index = rows === count ? Math.floor(cell / columns) : columns === count ? cell % columns : rows * columns === count ? cell : -1;
      if (index >= 0 && index < count) excluded.add(index);
    }
  }
  return Array.from(excluded).sort((a, b) => a - b);
}

function reconcileChartSeries(chart: XlsxChart, seriesNodes: Element[], resolveReference: ChartReferenceResolver, workbook?: Workbook) {
  const sameCount = seriesNodes.length === chart.series.length;
  const unmatched = new Set(chart.series);
  chart.series = seriesNodes.map((node, index) => {
    const categoriesRef = chartReferenceFromXml(getFirstLocalChild(node, "cat") ?? getFirstLocalChild(node, "xVal"), "category");
    const valuesRef = chartReferenceFromXml(getFirstLocalChild(node, "val") ?? getFirstLocalChild(node, "yVal"), "value");
    const bubbleSizeRef = chartReferenceFromXml(getFirstLocalChild(node, "bubbleSize"), "value");
    const title = getFirstLocalChild(node, "tx");
    const nameFormula = getFirstLocalDescendant(title, "f")?.textContent ?? undefined;
    const name = getFirstLocalDescendant(title, "v")?.textContent ?? undefined;
    const existing = sameCount ? chart.series[index] : undefined;
    const matching = (existing ? [existing] : Array.from(unmatched)).find((series) => {
      const sameName = nameFormula ? series.raw?.name === nameFormula : series.name === name;
      const sameCategories = categoriesRef?.formula ? series.categoriesRef?.formula === categoriesRef.formula
        : !series.categoriesRef?.formula && JSON.stringify(series.categories) === JSON.stringify(categoriesRef?.values ?? []);
      const sameValues = valuesRef?.formula ? series.valuesRef?.formula === valuesRef.formula
        : !series.valuesRef?.formula && JSON.stringify(series.values) === JSON.stringify(valuesRef?.values ?? []);
      const sameBubbleSizes = bubbleSizeRef?.formula ? series.bubbleSizeRef?.formula === bubbleSizeRef.formula
        : !series.bubbleSizeRef?.formula && JSON.stringify(series.bubbleSizes ?? []) === JSON.stringify(bubbleSizeRef?.values ?? []);
      return sameName && sameCategories && sameValues && sameBubbleSizes;
    });
    if (matching) {
      unmatched.delete(matching);
      return matching;
    }
    if (workbook) {
      const asRaw = (reference: XlsxChartReference | null, mode: "category" | "value") => reference && ({
        refType: reference.refType, formula: reference.formula,
        [mode === "value" ? "numbers" : "strings"]: reference.values
      });
      const normalized = normalizeChartSeries(workbook, chart.workbookSheetIndex, `${chart.id}-source`, {
        name: nameFormula ?? name,
        categories: asRaw(categoriesRef, "category"), values: asRaw(valuesRef, "value"), bubbleSize: asRaw(bubbleSizeRef, "value")
      }, index);
      return { ...existing, ...normalized, id: existing?.id ?? normalized.id, raw: { ...existing?.raw, ...normalized.raw } };
    }
    const categories = resolveReference(categoriesRef, chart.workbookSheetIndex, "category");
    const values = resolveReference(valuesRef, chart.workbookSheetIndex, "value");
    const bubbleSizes = resolveReference(bubbleSizeRef, chart.workbookSheetIndex, "value");
    const resolvedName = nameFormula ? resolveReference({ formula: nameFormula }, chart.workbookSheetIndex, "category") : null;
    return {
      ...existing,
      id: existing?.id ?? `${chart.id}-source-series-${index}`,
      name: resolvedName?.[0]?.toString() ?? name,
      categories: categories ?? categoriesRef?.values ?? [],
      categoriesRef,
      values: (values ?? valuesRef?.values ?? []).map(cellValueToNumber),
      valuesRef,
      bubbleSizes: (bubbleSizes ?? bubbleSizeRef?.values ?? []).map(cellValueToNumber),
      bubbleSizeRef,
      dataPoints: [],
      raw: {
        ...existing?.raw,
        name: nameFormula,
        chartCategoryReferenceValues: categories,
        unresolvedCategoriesReference: Boolean(categoriesRef?.formula && !categories),
        unresolvedValuesReference: Boolean(valuesRef?.formula && !values),
        unresolvedBubbleSizeReference: Boolean(bubbleSizeRef?.formula && !bubbleSizes)
      }
    } satisfies XlsxChartSeries;
  }).map(series => {
    const categories = resolveReference.external(series.categoriesRef ?? null, "category");
    const values = resolveReference.external(series.valuesRef ?? null, "value");
    const bubbleSizes = resolveReference.external(series.bubbleSizeRef ?? null, "value");
    const name = typeof series.raw?.name === "string" ? resolveReference.external({ formula: series.raw.name }, "category") : null;
    if (!categories && !values && !bubbleSizes && !name) return series;
    return {
      ...series,
      name: name ? String(name[0] ?? "") : series.name,
      categories: categories ?? series.categories,
      values: values ? values.map(cellValueToNumber) : series.values,
      bubbleSizes: bubbleSizes ? bubbleSizes.map(cellValueToNumber) : series.bubbleSizes,
      raw: {
        ...series.raw,
        ...(categories ? {
          chartCategoryReferenceValues: categories,
          chartCategoryNumericValues: resolveReference.external(series.categoriesRef ?? null, "value"),
          unresolvedCategoriesReference: false
        } : {}),
        ...(values ? { unresolvedValuesReference: false } : {}),
        ...(bubbleSizes ? { unresolvedBubbleSizeReference: false } : {}),
        ...(name ? { unresolvedNameReference: false } : {})
      }
    };
  });
}

function applyChartSeriesStyleFromXml(chart: XlsxChart, chartTypeNode: Element, themePalette?: XlsxThemePalette | null) {
  const seriesNodes = getLocalChildren(chartTypeNode, "ser");
  chart.series = chart.series.map((series, index) => {
    const seriesNode = seriesNodes[index];
    if (!seriesNode) {
      return series;
    }

    const shapeProperties = getFirstLocalChild(seriesNode, "spPr");
    const markerNode = getFirstLocalChild(seriesNode, "marker");
    const markerShapeProperties = getFirstLocalChild(markerNode ?? chartTypeNode, "spPr");
    const lineStyle = resolveChartLineStyle(shapeProperties, themePalette);
    const markerLineStyle = resolveChartLineStyle(markerShapeProperties, themePalette);
    const fillColor = resolveChartFillColor(shapeProperties, themePalette);
    const markerSize = readChartNumericAttribute(markerNode, "size");
    const markerSymbolNode = markerNode ? getFirstLocalChild(markerNode, "symbol") : null;
    const markerSymbol = markerSymbolNode?.getAttribute("val")
      ?? (markerNode
        || chart.chartType === "Scatter"
        || ["marker", "lineMarker", "smoothMarker"].includes(chart.scatterStyle ?? "")
        || readChartBooleanAttribute(chartTypeNode, "marker") === true
        ? "auto"
        : series.markerSymbol);
    const pointStyles = parseChartPointStyles(seriesNode, themePalette);
    const seriesExplosion = readChartNumericAttribute(seriesNode, "explosion");
    const invertNegativeStyle = parseInvertNegativeStyle(seriesNode, themePalette);
    const invertIfNegative = readChartBooleanAttribute(seriesNode, "invertIfNegative");
    const isScatterChart = chartTypeNode.localName === "scatterChart" || chartTypeNode.localName === "bubbleChart";
    const cachedHierarchy = parseChartHierarchyCategories(getFirstLocalChild(seriesNode, "cat"));
    const hierarchy = cachedHierarchy ? hydrateChartHierarchy(series, cachedHierarchy) : undefined;
    const cachedCategories = isScatterChart
      ? (
          parseChartCacheValues(getFirstLocalChild(seriesNode, "xVal"), "numCache", "value")
          ?? parseChartMultiLevelCacheValues(getFirstLocalChild(seriesNode, "xVal"), "category")
        )
      : (
          parseChartCacheValues(getFirstLocalChild(seriesNode, "cat"), "strCache", "category")
          ?? parseChartCacheValues(getFirstLocalChild(seriesNode, "cat"), "numCache", "category")
          ?? parseChartMultiLevelCacheValues(getFirstLocalChild(seriesNode, "cat"), "category")
        );
    const cachedValues = isScatterChart
      ? parseChartCacheValues(getFirstLocalChild(seriesNode, "yVal"), "numCache", "value")
      : parseChartCacheValues(getFirstLocalChild(seriesNode, "val"), "numCache", "value");
    const cachedBubbleSizes = chart.chartType === "Bubble"
      ? parseChartCacheValues(getFirstLocalChild(seriesNode, "bubbleSize"), "numCache", "value")
      : null;
    const existingShapeProperties = series.shapeProperties && typeof series.shapeProperties === "object"
      ? series.shapeProperties as Record<string, unknown>
      : null;
    const rawFillColor = typeof existingShapeProperties?.solidFillHex === "string"
      ? normalizeHexColor(existingShapeProperties.solidFillHex)
      : null;
    const rawLineColor = typeof existingShapeProperties?.lineColorHex === "string"
      ? normalizeHexColor(existingShapeProperties.lineColorHex)
      : null;
    const resolvedLineColor = lineStyle.hidden
      ? undefined
      : rawLineColor ?? lineStyle.color ?? rawFillColor ?? fillColor ?? series.lineColor ?? series.color;

    const hasCategoryReference = typeof series.categoriesRef?.formula === "string" && series.categoriesRef.formula.length > 0 && !series.raw?.unresolvedCategoriesReference;
    const hasValueReference = typeof series.valuesRef?.formula === "string" && series.valuesRef.formula.length > 0 && !series.raw?.unresolvedValuesReference;
    const hasBubbleSizeReference = typeof series.bubbleSizeRef?.formula === "string" && series.bubbleSizeRef.formula.length > 0 && !series.raw?.unresolvedBubbleSizeReference;

    return {
      ...series,
      raw: hierarchy ? { ...series.raw, chartHierarchyCategories: hierarchy } : series.raw,
      name: series.raw?.unresolvedNameReference
        ? parseChartCacheValues(getFirstLocalChild(seriesNode, "tx"), "strCache", "category")?.[0]?.toString() ?? series.name
        : series.name,
      bubbleSizes: !hasBubbleSizeReference && cachedBubbleSizes
        ? cachedBubbleSizes.map((value) => (typeof value === "number" && Number.isFinite(value) ? value : null))
        : series.bubbleSizes,
      categories: hierarchy ? Array.from({ length: hierarchy.length }, (_, index) =>
        hierarchy[index]?.find((entry) => entry.level === 0)?.label ?? null)
        : !hasCategoryReference && cachedCategories ? cachedCategories : series.categories,
      color: rawFillColor ?? rawLineColor ?? fillColor ?? lineStyle.color ?? series.color,
      dataPointStyles: pointStyles.length > 0 ? pointStyles : series.dataPointStyles,
      lineColor: resolvedLineColor,
      lineWidthPx: lineStyle.hidden ? undefined : lineStyle.widthPx ?? series.lineWidthPx,
      markerColor: resolveChartFillColor(markerShapeProperties, themePalette)
        ?? rawFillColor
        ?? rawLineColor
        ?? fillColor
        ?? lineStyle.color
        ?? undefined,
      markerLineColor: markerLineStyle.color
        ?? rawLineColor
        ?? rawFillColor
        ?? lineStyle.color
        ?? fillColor
        ?? undefined,
      markerSize: markerSize ?? series.markerSize,
      markerSymbol,
      smooth: readChartBooleanAttribute(seriesNode, "smooth") ?? series.smooth,
      invertIfNegative: invertIfNegative ?? series.invertIfNegative,
      shapeProperties: {
        ...series.shapeProperties,
        xmlExplosion: seriesExplosion ?? undefined,
        xmlFillHidden: getFirstLocalChild(shapeProperties, "noFill") ? true : undefined,
        xmlFillColor: fillColor ?? undefined,
        xmlLineHidden: lineStyle.hidden ? true : undefined,
        xmlLineColor: lineStyle.color ?? undefined,
        xmlLineWidthPx: lineStyle.widthPx ?? undefined,
        xmlMarkerFillColor: resolveChartFillColor(markerShapeProperties, themePalette) ?? undefined,
        xmlMarkerFillHidden: getFirstLocalChild(markerShapeProperties, "noFill") ? true : undefined,
        xmlMarkerLineColor: markerLineStyle.color ?? undefined,
        xmlMarkerLineHidden: markerLineStyle.hidden ? true : undefined,
        xmlNegativeFillColor: invertNegativeStyle.color ?? undefined,
        xmlNegativeLineColor: invertNegativeStyle.lineColor ?? undefined
      },
      negativeColor: invertNegativeStyle.color ?? series.negativeColor,
      negativeLineColor: invertNegativeStyle.lineColor ?? series.negativeLineColor,
      values: !hasValueReference && cachedValues
        ? cachedValues.map((value) => (typeof value === "number" && Number.isFinite(value) ? value : null))
        : series.values
    };
  });
}

function applyChartStyleFromXml(
  chart: XlsxChart,
  chartPath: string | undefined,
  archive: Record<string, Uint8Array>,
  themePalette: XlsxThemePalette | null | undefined,
  resolveReference: ChartReferenceResolver,
  workbook?: Workbook
) {
  if (chart.raw?.pivotSource && chart.raw?.pivotModified) return;
  const chartXml = readArchiveText(archive, chartPath);
  if (!chartXml) {
    return;
  }
  const relationships = chartPath ? readChartRelationships(archive, chartPath) : new Map<string, string>();
  const workbookRelationships = readChartRelationships(archive, "xl/workbook.xml");
  const themePath = [...workbookRelationships].find(([type]) => type.endsWith("/theme"))?.[1];
  const themeXml = readArchiveText(archive, themePath ?? "xl/theme/theme1.xml") ?? undefined;
  const images = readChartImages(archive, chartPath);
  const drawings = readChartDrawings(archive, chartPath);
  const fallbackPointStylesBySeries = parseFallbackPointStylesFromChartXml(chartXml, themePalette);
  const fallbackSeriesStyles = parseFallbackSeriesStylesFromChartXml(chartXml, themePalette);
  const fallbackBubbleSizesBySeries = parseFallbackBubbleSizesFromChartXml(chartXml);
  const applyFallbackSeriesStyles = () => {
    if (fallbackBubbleSizesBySeries.length > 0) {
      chart.series = chart.series.map((series, seriesIndex) => {
        const fallbackBubbleSizes = fallbackBubbleSizesBySeries[seriesIndex] ?? [];
        if (fallbackBubbleSizes.length === 0) {
          return series;
        }

        const currentNumericPointCount = (series.bubbleSizes ?? []).filter(
          (value): value is number => typeof value === "number" && Number.isFinite(value)
        ).length;
        const fallbackNumericPointCount = fallbackBubbleSizes.filter(
          (value): value is number => typeof value === "number" && Number.isFinite(value)
        ).length;

        if (currentNumericPointCount >= fallbackNumericPointCount) {
          return series;
        }

        return {
          ...series,
          bubbleSizes: fallbackBubbleSizes
        };
      });
    }

    if (fallbackPointStylesBySeries.length > 0) {
      chart.series = chart.series.map((series, seriesIndex) => {
        const fallbackPointStyles = fallbackPointStylesBySeries[seriesIndex] ?? [];
        if (fallbackPointStyles.length === 0) {
          return series;
        }

        const existingByIndex = new Map((series.dataPointStyles ?? []).map((entry) => [entry.index, entry]));
        for (const fallbackStyle of fallbackPointStyles) {
          const existing = existingByIndex.get(fallbackStyle.index);
          existingByIndex.set(fallbackStyle.index, {
            color: existing?.color ?? fallbackStyle.color,
            explosion: existing?.explosion ?? fallbackStyle.explosion,
            index: fallbackStyle.index,
            lineColor: existing?.lineColor ?? fallbackStyle.lineColor
          });
        }

        return {
          ...series,
          dataPointStyles: Array.from(existingByIndex.values()).sort((left, right) => left.index - right.index)
        };
      });
    }

    if (fallbackSeriesStyles.length > 0) {
      chart.series = chart.series.map((series, seriesIndex) => {
        const fallbackStyle = fallbackSeriesStyles[seriesIndex];
        if (!fallbackStyle) {
          return series;
        }
        const fallbackColor = fallbackStyle.color ?? fallbackStyle.lineColor;
        return {
          ...series,
          color: series.color ?? fallbackColor,
          lineColor: series.lineColor ?? fallbackStyle.lineColor ?? fallbackColor,
          markerColor: series.markerColor ?? fallbackColor ?? series.color,
          markerLineColor: series.markerLineColor ?? fallbackStyle.lineColor ?? fallbackColor ?? series.lineColor
        };
      });
    }
  };
  const applyRelationshipStyles = () => {
    chart.chartColorPalette = readChartColorPalette(archive, relationships.get(CHART_COLOR_STYLE_REL_TYPE), themePalette);
    chart.raw = { ...chart.raw, hasCustomChartColorStyle: Boolean(chart.chartColorPalette?.length) };
    const styleAppearance = readChartStyleAppearance(
      archive,
      relationships.get(CHART_STYLE_REL_TYPE),
      themePalette
    );
    chart.axisLabelColor = styleAppearance.axisLabelColor ?? chart.axisLabelColor;
    chart.axisLineColor = styleAppearance.axisLineColor ?? chart.axisLineColor;
    chart.chartAreaBorderColor = styleAppearance.chartAreaBorderColor ?? chart.chartAreaBorderColor;
    chart.chartAreaFillColor = styleAppearance.chartAreaFillColor ?? chart.chartAreaFillColor;
    chart.chartColorPaletteOffset = styleAppearance.paletteOffset ?? chart.chartColorPaletteOffset;
    chart.textColor = styleAppearance.textColor ?? chart.textColor;
    chart.titleColor = styleAppearance.titleColor ?? chart.titleColor;
    return styleAppearance;
  };
  const applyModernChartExStyles = () => {
    const modernPlotAreaNode = chartDocument?.documentElement
      ? getFirstLocalDescendant(chartDocument.documentElement, "plotArea")
      : null;
    if (!modernPlotAreaNode) {
      return;
    }

    const parseModernBinning = (seriesNode: Element) => {
      const layoutPrNode = getFirstLocalChild(seriesNode, "layoutPr");
      const binningNode = layoutPrNode ? getFirstLocalChild(layoutPrNode, "binning") : null;
      if (!binningNode) {
        return null;
      }
      const binning: Record<string, unknown> = {};
      for (const attribute of Array.from(binningNode.attributes)) {
        const rawValue = attribute.value;
        const numeric = Number(rawValue);
        binning[attribute.localName || attribute.name] = Number.isFinite(numeric) && rawValue.trim() !== ""
          ? numeric
          : rawValue;
      }
      return Object.keys(binning).length > 0 ? binning : {};
    };

    const plotAreaShapeProperties = getFirstLocalChild(modernPlotAreaNode, "spPr");
    if (plotAreaShapeProperties) {
      const plotAreaFillColor = resolveChartFillColor(plotAreaShapeProperties, themePalette);
      const plotAreaLineStyle = resolveChartLineStyle(plotAreaShapeProperties, themePalette);
      if (plotAreaFillColor) {
        chart.chartAreaFillColor = chart.chartAreaFillColor ?? plotAreaFillColor;
      }
      if (plotAreaLineStyle.color) {
        chart.chartAreaBorderColor = chart.chartAreaBorderColor ?? plotAreaLineStyle.color;
      }
    }

    const modernSeriesNodes = getLocalDescendants(modernPlotAreaNode, "series");
    if (modernSeriesNodes.length === 0) {
      return;
    }

    chart.series = chart.series.map((series, seriesIndex) => {
      const modernSeriesNode = modernSeriesNodes[seriesIndex] ?? null;
      if (!modernSeriesNode) {
        return series;
      }
      const valueColorsNode = getFirstLocalChild(modernSeriesNode, "valueColors");
      const valueColors = valueColorsNode
        ? Array.from(valueColorsNode.childNodes)
          .filter((node): node is Element => node.nodeType === Node.ELEMENT_NODE)
          .map((node) => resolveChartColorNode(findFirstChartColorElement(node) ?? node, themePalette))
          .filter((value): value is string => typeof value === "string" && value.length > 0)
        : [];
      const nextRaw = valueColors.length > 0
        ? {
            ...(series.raw && typeof series.raw === "object" ? series.raw as Record<string, unknown> : {}),
            valueColors
          }
        : series.raw;
      const seriesShapeProperties = getFirstLocalChild(modernSeriesNode, "spPr");
      if (!seriesShapeProperties) {
        return nextRaw === series.raw
          ? series
          : {
              ...series,
              raw: nextRaw
            };
      }
      const fillColor = resolveChartFillColor(seriesShapeProperties, themePalette);
      const lineStyle = resolveChartLineStyle(seriesShapeProperties, themePalette);
      const fallbackColor = fillColor ?? lineStyle.color ?? undefined;
      return {
        ...series,
        color: series.color ?? fallbackColor,
        lineColor: series.lineColor ?? lineStyle.color ?? fillColor ?? fallbackColor,
        lineWidthPx: series.lineWidthPx ?? (typeof lineStyle.widthPx === "number" ? lineStyle.widthPx : undefined),
        markerColor: series.markerColor ?? fallbackColor ?? series.color,
        markerLineColor: series.markerLineColor ?? lineStyle.color ?? fallbackColor ?? series.lineColor,
        raw: nextRaw
      };
    });

    const seriesLayouts = modernSeriesNodes.map((node) => node.getAttribute("layoutId") ?? node.getAttribute("layout"));
    const clusteredColumnIndex = seriesLayouts.findIndex((layout) => layout === "clusteredColumn");
    if (clusteredColumnIndex >= 0) {
      const clusteredNode = modernSeriesNodes[clusteredColumnIndex] ?? null;
      const parsedBinning = clusteredNode ? parseModernBinning(clusteredNode) : null;
      if (parsedBinning) {
        const syntheticRawSeries: Record<string, unknown> = {
          layoutId: "clusteredColumn",
          layoutPr: {
            binning: parsedBinning
          }
        };
        const hasParetoLine = seriesLayouts.includes("paretoLine");
        const replaceColumnSeries = (series: XlsxChartSeries | null | undefined) => (
          series ? buildChartExHistogramSeries(series, syntheticRawSeries, hasParetoLine) : null
        );

        if (chart.typeGroups && chart.typeGroups.length > 0) {
          const nextTypeGroups = chart.typeGroups.map((group) => ({ ...group, series: [...group.series] }));
          const columnGroupIndex = nextTypeGroups.findIndex((group) => group.chartType === "ColumnClustered");
          if (columnGroupIndex >= 0) {
            const originalColumnSeries = nextTypeGroups[columnGroupIndex]?.series[0] ?? null;
            const binnedColumnSeries = replaceColumnSeries(originalColumnSeries);
            if (binnedColumnSeries) {
              nextTypeGroups[columnGroupIndex].series = [binnedColumnSeries];
              const lineGroupIndex = nextTypeGroups.findIndex((group) => group.chartType === "Line");
              if (lineGroupIndex >= 0 && nextTypeGroups[lineGroupIndex]?.series[0]) {
                const originalLineSeries = nextTypeGroups[lineGroupIndex].series[0];
                const recomputedLine = buildChartExParetoLineSeries(
                  binnedColumnSeries,
                  {
                    text: originalLineSeries.name,
                    ...(originalLineSeries.raw && typeof originalLineSeries.raw === "object"
                      ? originalLineSeries.raw as Record<string, unknown>
                      : {})
                  },
                  0
                );
                nextTypeGroups[lineGroupIndex].series = [
                  {
                    ...originalLineSeries,
                    categories: recomputedLine.categories,
                    categoriesRef: recomputedLine.categoriesRef,
                    raw: recomputedLine.raw,
                    values: recomputedLine.values
                  }
                ];
                chart.series = [binnedColumnSeries, nextTypeGroups[lineGroupIndex].series[0]];
              } else {
                chart.series = [binnedColumnSeries];
              }
              chart.typeGroups = nextTypeGroups;
            }
          } else if (chart.series[0]) {
            const binnedSeries = replaceColumnSeries(chart.series[0]);
            if (binnedSeries) {
              chart.series = [binnedSeries];
            }
          }
        } else if (chart.series[0]) {
          const binnedSeries = replaceColumnSeries(chart.series[0]);
          if (binnedSeries) {
            chart.series = [binnedSeries];
          }
        }
      }
    }
  };

  const chartDocument = parseXml(chartXml);
  const chartNode = chartDocument ? getFirstLocalDescendant(chartDocument, "chart") : null;
  const plotAreaNode = chartNode ? getFirstLocalChild(chartNode, "plotArea") : null;
  const styleIdNode = chartDocument?.documentElement ? getFirstLocalDescendant(chartDocument.documentElement, "style") : null;
  const chartTypeNode = findPrimaryChartTypeNode(plotAreaNode);

  if (!chartNode || !chartTypeNode) {
    applyRelationshipStyles();
    const fallbackStyleId = readChartNumericAttribute(styleIdNode, "style");
    if (typeof fallbackStyleId === "number" && Number.isFinite(fallbackStyleId)) {
      chart.chartStyleId = fallbackStyleId;
    }
    const sourceSeries = chart.raw?.officeSourceSeries as XlsxChartSeries[] | undefined;
    if (chartDocument?.documentElement.namespaceURI === "http://schemas.microsoft.com/office/drawing/2014/chartex") {
      hydrateChartReferenceCaches(chartDocument, chart.workbookSheetIndex, resolveReference, workbook);
      chart.renderSource = {
        kind: chart.chartExLayout ?? "",
        seriesTypes: getLocalDescendants(chartNode, "series").map(node => node.getAttribute("layoutId") ?? ""),
        sourceSeries,
        experimental: true,
        xml: serializeXml(chartDocument),
        images,
        drawings,
        themeXml,
        themeColors: themePalette ? Object.fromEntries(Object.entries(THEME_COLOR_INDEX_BY_NAME).flatMap(([key, index]) => {
          const color = themePalette.colorsByIndex[index];
          return color ? [[key, color]] : [];
        })) : undefined,
        themeOverrideXml: readArchiveText(archive, relationships.get("http://schemas.openxmlformats.org/officeDocument/2006/relationships/themeOverride")) ?? undefined,
        styleXml: readArchiveText(archive, relationships.get(CHART_STYLE_REL_TYPE)) ?? undefined,
        colorStyleXml: readArchiveText(archive, relationships.get(CHART_COLOR_STYLE_REL_TYPE)) ?? undefined
      };
    }
    applyModernChartExStyles();
    applyFallbackSeriesStyles();
    applyBuiltinChartDefaults(chart, themePalette);
    return;
  }
  const plotArea = plotAreaNode;
  if (!plotArea) {
    applyRelationshipStyles();
    applyFallbackSeriesStyles();
    applyBuiltinChartDefaults(chart, themePalette);
    return;
  }

  switch (chartTypeNode.localName) {
    case "barChart":
    case "bar3DChart": {
      const grouping = getFirstLocalChild(chartTypeNode, "grouping")?.getAttribute("val");
      const barDir = getFirstLocalChild(chartTypeNode, "barDir")?.getAttribute("val");
      const isHorizontalBar = barDir === "bar";
      chart.is3d = chartTypeNode.localName === "bar3DChart" ? true : chart.is3d;
      if (grouping === "percentStacked") {
        chart.chartType = isHorizontalBar ? "BarPercentStacked" : "ColumnPercentStacked";
      } else if (grouping === "stacked") {
        chart.chartType = isHorizontalBar ? "BarStacked" : "ColumnStacked";
      } else {
        chart.chartType = isHorizontalBar ? "BarClustered" : "ColumnClustered";
      }
      break;
    }
    case "areaChart":
    case "area3DChart": {
      const grouping = getFirstLocalChild(chartTypeNode, "grouping")?.getAttribute("val");
      chart.is3d = chartTypeNode.localName === "area3DChart" ? true : chart.is3d;
      if (grouping === "stacked") {
        chart.chartType = "AreaStacked";
      } else if (grouping === "percentStacked") {
        chart.chartType = "AreaPercentStacked";
      } else {
        chart.chartType = "Area";
      }
      break;
    }
    case "lineChart":
    case "line3DChart": {
      const grouping = getFirstLocalChild(chartTypeNode, "grouping")?.getAttribute("val");
      chart.is3d = chartTypeNode.localName === "line3DChart" ? true : chart.is3d;
      if (grouping === "stacked") {
        chart.chartType = "LineStacked";
      } else if (grouping === "percentStacked") {
        chart.chartType = "LinePercentStacked";
      } else {
        chart.chartType = "Line";
      }
      break;
    }
    case "pieChart":
      chart.chartType = "Pie";
      break;
    case "pie3DChart":
      chart.chartType = "Pie3D";
      chart.is3d = true;
      break;
    case "doughnutChart":
      chart.chartType = "Doughnut";
      break;
    case "ofPieChart":
      chart.chartType = "BarOfPie";
      break;
    case "scatterChart":
      chart.chartType = resolveScatterChartType(getFirstLocalChild(chartTypeNode, "scatterStyle")?.getAttribute("val"));
      break;
    case "radarChart":
      chart.chartType = "Radar";
      break;
    case "surfaceChart":
      chart.chartType = "Surface";
      chart.is3d = false;
      break;
    case "surface3DChart":
      chart.chartType = "Surface";
      chart.is3d = true;
      break;
    case "stockChart":
      chart.chartType = "Stock";
      break;
    case "bubbleChart":
      chart.chartType = "Bubble";
      break;
    default:
      break;
  }

  const legendNode = getFirstLocalChild(chartNode, "legend");
  const legendPosition = legendNode ? getFirstLocalChild(legendNode, "legendPos")?.getAttribute("val") ?? undefined : undefined;
  const legendOverlay = legendNode ? getFirstLocalChild(legendNode, "overlay")?.getAttribute("val") : undefined;

  chart.legend = legendNode ? {
    overlay: legendOverlay === "1",
    position: normalizeLegendPosition(legendPosition),
    raw: chart.legend?.raw
  } : chart.legend;
  const plotVisibleOnly = readChartBooleanAttribute(chartNode, "plotVisOnly");
  if (plotVisibleOnly !== undefined) {
    chart.plotVisibleOnly = plotVisibleOnly;
  }
  chart.displayBlanksAs = getFirstLocalChild(chartNode, "dispBlanksAs")?.getAttribute("val") ?? chart.displayBlanksAs;
  const styleId = Number(styleIdNode?.getAttribute("val") ?? Number.NaN);
  chart.chartStyleId = Number.isFinite(styleId) ? styleId : chart.chartStyleId;
  chart.firstSliceAngle = readChartNumericAttribute(chartTypeNode, "firstSliceAng") ?? chart.firstSliceAngle;
  chart.gapWidth = readChartNumericAttribute(chartTypeNode, "gapWidth") ?? chart.gapWidth;
  chart.overlap = readChartNumericAttribute(chartTypeNode, "overlap") ?? chart.overlap;
  chart.bubbleScale = readChartNumericAttribute(chartTypeNode, "bubbleScale") ?? chart.bubbleScale;
  chart.varyColors = readChartBooleanAttribute(chartTypeNode, "varyColors") ?? chart.varyColors;
  const bubble3dNode = getFirstLocalChild(chartTypeNode, "bubble3D");
  chart.bubble3d = bubble3dNode
    ? bubble3dNode.getAttribute("val") !== "0"
    : chart.bubble3d;
  chart.holeSize = readChartNumericAttribute(chartTypeNode, "holeSize") ?? chart.holeSize;
  chart.radarStyle = getFirstLocalChild(chartTypeNode, "radarStyle")?.getAttribute("val") ?? chart.radarStyle;
  chart.scatterStyle = getFirstLocalChild(chartTypeNode, "scatterStyle")?.getAttribute("val") ?? chart.scatterStyle;
  chart.shape3d = getFirstLocalChild(chartTypeNode, "shape")?.getAttribute("val") ?? chart.shape3d;
  const wireframeNode = getFirstLocalChild(chartTypeNode, "wireframe");
  chart.wireframe = wireframeNode
    ? wireframeNode.getAttribute("val") !== "0"
    : chart.wireframe;
  const chartTypeDataLabels = parseChartDataLabelsFromXml(getFirstLocalChild(chartTypeNode, "dLbls"));
  const firstSeriesNode = getLocalChildren(chartTypeNode, "ser")[0] ?? null;
  const seriesDataLabels = parseChartDataLabelsFromXml(getFirstLocalChild(firstSeriesNode, "dLbls"));
  chart.dataLabels = chartTypeDataLabels ?? seriesDataLabels ?? chart.dataLabels;
  const seriesSp3dNode = firstSeriesNode ? getFirstLocalDescendant(firstSeriesNode, "sp3d") : null;
  chart.surfaceMaterial = seriesSp3dNode?.getAttribute("prstMaterial") ?? chart.surfaceMaterial;
  const bandFormatsNode = getLocalChildren(chartTypeNode, "bandFmts")[0] ?? null;
  const bandFormatNodes = bandFormatsNode ? getLocalChildren(bandFormatsNode, "bandFmt") : [];
  const bandFormatColors: Record<number, string> = Object.create(null);
  const bandFormatLineColors: Record<number, string> = Object.create(null);
  const bandFormatLineWidths: Record<number, number> = Object.create(null);
  for (const bandFormatNode of bandFormatNodes) {
    const index = readChartNumericAttribute(bandFormatNode, "idx");
    if (index == null || !Number.isInteger(index) || index < 0 || index > 0xffffffff) {
      continue;
    }
    const shapeProperties = getFirstLocalChild(bandFormatNode, "spPr");
    const fillColor = getFirstLocalChild(shapeProperties, "noFill") ? "transparent" : resolveChartFillColor(shapeProperties, themePalette);
    const lineStyle = resolveChartLineStyle(shapeProperties, themePalette);
    const lineColor = lineStyle.hidden ? "transparent" : lineStyle.color;
    const lineWidth = Number(getFirstLocalChild(shapeProperties, "ln")?.getAttribute("w") ?? Number.NaN);
    if (fillColor) bandFormatColors[index] = fillColor;
    if (lineColor) bandFormatLineColors[index] = lineColor;
    if (Number.isFinite(lineWidth) && lineWidth >= 0) bandFormatLineWidths[index] = lineWidth / EMU_PER_PIXEL;
  }

  chart.raw = {
    ...(chart.raw ?? {}),
    bandFormatColors: Object.keys(bandFormatColors).length > 0 ? bandFormatColors : undefined,
    bandFormatLineColors: Object.keys(bandFormatLineColors).length > 0 ? bandFormatLineColors : undefined,
    bandFormatLineWidths: Object.keys(bandFormatLineWidths).length > 0 ? bandFormatLineWidths : undefined,
    date1904: readChartBooleanAttribute(chartDocument?.documentElement ?? null, "date1904"),
    titleOverlay: readChartBooleanAttribute(getFirstLocalChild(chartNode, "title"), "overlay"),
    bubble3d: chart.bubble3d,
    grouping: getFirstLocalChild(chartTypeNode, "grouping")?.getAttribute("val") ?? undefined,
    ofPieType: getFirstLocalChild(chartTypeNode, "ofPieType")?.getAttribute("val") ?? undefined,
    shape: getFirstLocalChild(chartTypeNode, "shape")?.getAttribute("val") ?? undefined,
    secondPieSize: readChartNumericAttribute(chartTypeNode, "secondPieSize"),
    scatterStyle: chart.scatterStyle,
    splitPos: readChartNumericAttribute(chartTypeNode, "splitPos"),
    splitType: getFirstLocalChild(chartTypeNode, "splitType")?.getAttribute("val") ?? undefined,
    xmlChartType: chartTypeNode.localName
  };
  const view3dNode = getFirstLocalDescendant(chartNode, "view3D");
  if (view3dNode) {
    chart.view3d = {
      depthPercent: readChartNumericAttribute(view3dNode, "depthPercent"),
      heightPercent: readChartNumericAttribute(view3dNode, "hPercent"),
      perspective: readChartNumericAttribute(view3dNode, "perspective"),
      rAngAx: getFirstLocalChild(view3dNode, "rAngAx")?.getAttribute("val") === "1",
      rotX: readChartNumericAttribute(view3dNode, "rotX"),
      rotY: readChartNumericAttribute(view3dNode, "rotY")
    };
  }
  for (const key of ["floor", "sideWall", "backWall"] as const) {
    const wall = readChartWallFromXml(getFirstLocalChild(chartNode, key), themePalette);
    if (wall) {
      chart[key] = wall;
      const defaults = chart.raw?.builtinSurfaceDefaults as Record<string, unknown> | undefined;
      if (defaults) chart.raw = { ...chart.raw, builtinSurfaceDefaults: { ...defaults, [key]: undefined } };
    }
  }

  const styleAppearance = applyRelationshipStyles();
  const chartTextTypeface = readChartTextTypeface(getFirstLocalChild(chartNode, "txPr"), themePalette);
  const titleTypeface = readChartTextTypeface(getFirstLocalDescendant(chartNode, "title"), themePalette);
  chart.fontFamily = chartTextTypeface ?? chart.fontFamily;
  chart.titleFontFamily = titleTypeface ?? chart.titleFontFamily ?? chart.fontFamily;

  const chartAreaShapeProperties = chartDocument?.documentElement
    ? getFirstLocalChild(chartDocument.documentElement, "spPr")
    : null;
  const plotAreaShapeProperties = getFirstLocalChild(plotArea, "spPr");
  const chartAreaNoFill = chartAreaShapeProperties ? getFirstLocalChild(chartAreaShapeProperties, "noFill") != null : false;
  const plotAreaNoFill = plotAreaShapeProperties ? getFirstLocalChild(plotAreaShapeProperties, "noFill") != null : false;
  chart.raw = {
    ...(chart.raw ?? {}),
    chartAreaNoFill: styleAppearance.chartAreaNoFill === true || chartAreaNoFill,
    plotAreaNoFill,
    plotAreaFillColor: resolveChartFillColor(plotAreaShapeProperties, themePalette) ?? undefined,
    plotAreaLineColor: resolveChartLineStyle(plotAreaShapeProperties, themePalette).color ?? undefined
  };
  if (chartAreaShapeProperties) {
    const chartAreaFillColor = resolveChartFillColor(chartAreaShapeProperties, themePalette);
    if (chartAreaFillColor) {
      chart.chartAreaFillColor = chartAreaFillColor;
    } else if (getFirstLocalChild(chartAreaShapeProperties, "noFill")) {
      chart.chartAreaFillColor = "transparent";
    }
    const chartAreaLineStyle = resolveChartLineStyle(chartAreaShapeProperties, themePalette);
    if (chartAreaLineStyle.hidden) {
      chart.chartAreaBorderColor = "transparent";
    } else if (chartAreaLineStyle.color) {
      chart.chartAreaBorderColor = chartAreaLineStyle.color;
    }
  }
  if (!chart.chartAreaFillColor && (styleAppearance.chartAreaNoFill === true || plotAreaNoFill)) {
    chart.chartAreaFillColor = "transparent";
  }
  const categoryAxisNodes = [
    ...getLocalChildren(plotArea, "catAx"),
    ...getLocalChildren(plotArea, "dateAx")
  ];
  const valueAxisNodes = getLocalChildren(plotArea, "valAx");
  const seriesAxisNode = getLocalChildren(plotArea, "serAx")[0] ?? null;
  const isScatterLikeChart = (
    chart.chartType === "Scatter"
    || chart.chartType === "ScatterLines"
    || chart.chartType === "ScatterSmooth"
    || chart.chartType === "Bubble"
  );
  let categoryAxisNode = categoryAxisNodes[0] ?? null;
  let valueAxisNode = valueAxisNodes[0] ?? null;
  if (!categoryAxisNode && isScatterLikeChart && valueAxisNodes.length >= 2) {
    categoryAxisNode = valueAxisNodes.find((axisNode) => {
      const position = getFirstLocalChild(axisNode, "axPos")?.getAttribute("val");
      return position === "b" || position === "t";
    }) ?? valueAxisNodes[0];
    valueAxisNode = valueAxisNodes.find((axisNode) => {
      const position = getFirstLocalChild(axisNode, "axPos")?.getAttribute("val");
      return position === "l" || position === "r";
    }) ?? valueAxisNodes[1] ?? valueAxisNodes[0];
  }
  chart.categoryAxis = mergeChartAxis(chart.categoryAxis, readChartAxisFromXml(categoryAxisNode, themePalette));
  chart.valueAxis = mergeChartAxis(chart.valueAxis, readChartAxisFromXml(valueAxisNode, themePalette));
  chart.seriesAxis = mergeChartAxis(chart.seriesAxis, readChartAxisFromXml(seriesAxisNode, themePalette));
  chart.axes = chart.axes.length > 0
    ? chart.axes.map((axis, index) => (
      index === 0 && categoryAxisNode
        ? { ...axis, ...readChartAxisFromXml(categoryAxisNode, themePalette) }
        : index === 1 && valueAxisNode
          ? { ...axis, ...readChartAxisFromXml(valueAxisNode, themePalette) }
          : axis
    ))
    : chart.axes;
  if (seriesAxisNode) {
    const seriesAxis = readChartAxisFromXml(seriesAxisNode, themePalette);
    if (seriesAxis && !chart.axes.some((axis) => axis.id != null && axis.id === seriesAxis.id)) {
      chart.axes = [...chart.axes, seriesAxis as XlsxChartAxis];
    }
  }

  const groups = Array.from(plotArea.children).filter((entry) => entry.localName.endsWith("Chart"));
  const seriesTypes = groups.flatMap(group => getLocalChildren(group, "ser").map(() => group.localName.slice(0, -5)));
  const seriesNodes = groups.flatMap(group => getLocalChildren(group, "ser"));
  const dateAxisIds = new Set(getLocalChildren(plotArea, "dateAx").map(node => readChartNumericAttribute(node, "axId")));
  const dateCategorySeries = groups.flatMap(group => {
    const axisIds = getLocalChildren(group, "axId").map(node => Number(node.getAttribute("val")));
    const hasDates = axisIds.some(id => dateAxisIds.has(id)) || (axisIds.length === 0 && dateAxisIds.size > 0);
    return getLocalChildren(group, "ser").map(() => hasDates);
  });
  const indexedXSeries = seriesNodes.map(series => {
    const x = getFirstLocalChild(series, "xVal");
    return Boolean(x && (getFirstLocalChild(x, "multiLvlStrRef") || getFirstLocalChild(x, "strRef") || getFirstLocalChild(x, "strLit")));
  });
  reconcileChartSeries(chart, seriesNodes, resolveReference, workbook);
  const kind = chartTypeNode.localName.slice(0, -5);
  const stable = groups.length === 1 && !chart.is3d
    && ((kind === "line" && chart.chartType === "Line") || (kind === "bar" && chart.chartType === "ColumnClustered"))
    && !plotArea.querySelector("trendline, errBars, dropLines, hiLowLines, upDownBars, dateAx, multiLvlStrRef, pictureOptions");
  if (chartDocument) hydrateChartReferenceCaches(chartDocument, chart.workbookSheetIndex, resolveReference, workbook);
  chart.renderSource = {
    kind,
    seriesTypes,
    indexedXSeries,
    dateCategorySeries,
    experimental: !stable,
    xml: chartDocument ? serializeXml(chartDocument) : chartXml,
    images,
    drawings,
    themeXml,
    themeColors: themePalette ? Object.fromEntries(Object.entries(THEME_COLOR_INDEX_BY_NAME).flatMap(([key, index]) => {
      const color = themePalette.colorsByIndex[index];
      return color ? [[key, color]] : [];
    })) : undefined,
    themeOverrideXml: readArchiveText(archive, relationships.get("http://schemas.openxmlformats.org/officeDocument/2006/relationships/themeOverride")) ?? undefined,
    styleXml: readArchiveText(archive, relationships.get(CHART_STYLE_REL_TYPE)) ?? undefined,
    colorStyleXml: readArchiveText(archive, relationships.get(CHART_COLOR_STYLE_REL_TYPE)) ?? undefined
  };

  if (groups.length > 1) {
    let seriesOffset = 0;
    const hydratedSeries: XlsxChartSeries[] = [];
    chart.typeGroups = groups.map((node, index) => {
      const group = chart.typeGroups?.[index] ?? { chartType: node.localName.slice(0, -5), series: [] };
      const count = getLocalChildren(node, "ser").length;
      const groupChart = { ...chart, chartType: group.chartType, series: chart.series.slice(seriesOffset, seriesOffset + count) };
      applyChartSeriesStyleFromXml(groupChart, groups[index], themePalette);
      seriesOffset += count;
      hydratedSeries.push(...groupChart.series);
      return { ...group, series: groupChart.series };
    });
    chart.series = [...hydratedSeries, ...chart.series.slice(seriesOffset)];
  } else {
    applyChartSeriesStyleFromXml(chart, chartTypeNode, themePalette);
  }
  chart.series = chart.series.map((series, index) => {
    const raw = { ...series.raw, chartExcludedPointIndices: chartPointExclusions(chart, series, resolveReference, workbook) };
    if (!dateCategorySeries[index]) return { ...series, raw };
    const cachedNumbers = parseChartCacheValues(getFirstLocalChild(seriesNodes[index], "cat"), "numCache", "value");
    const currentNumbers = series.raw?.chartCategoryNumericValues as Array<number | null> | undefined;
    const numbers = !series.raw?.unresolvedCategoriesReference && currentNumbers
      ? currentNumbers : cachedNumbers ?? resolveReference(series.categoriesRef ?? null, chart.workbookSheetIndex, "value");
    return { ...series, raw: { ...raw, chartCategoryNumericValues: numbers } };
  });
  applyFallbackSeriesStyles();
  applyBuiltinChartDefaults(chart, themePalette);
}

function normalizeArchivePath(path: string) {
  return path.replace(/^\/+/, "").replace(/\\/g, "/");
}

function dirname(path: string) {
  const normalized = normalizeArchivePath(path);
  const index = normalized.lastIndexOf("/");
  return index >= 0 ? normalized.slice(0, index) : "";
}

function resolveRelationshipPath(basePath: string, target: string) {
  if (!target) {
    return "";
  }

  const normalizedTarget = target.replace(/\\/g, "/");
  if (normalizedTarget.startsWith("/")) {
    return normalizeArchivePath(normalizedTarget);
  }
  const normalizedBasePath = normalizeArchivePath(basePath);
  let baseDirectory = dirname(normalizedBasePath);
  if (normalizedBasePath.endsWith(".rels")) {
    const relsMarker = "/_rels/";
    const relsMarkerIndex = normalizedBasePath.lastIndexOf(relsMarker);
    if (relsMarkerIndex >= 0) {
      const ownerPrefix = normalizedBasePath.slice(0, relsMarkerIndex);
      const relFileName = normalizedBasePath.slice(relsMarkerIndex + relsMarker.length);
      const ownerFileName = relFileName.endsWith(".rels")
        ? relFileName.slice(0, -".rels".length)
        : relFileName;
      baseDirectory = dirname(`${ownerPrefix}/${ownerFileName}`);
    }
  }

  const segments = [...baseDirectory.split("/").filter(Boolean), ...normalizedTarget.split("/").filter(Boolean)];
  const resolved: string[] = [];
  for (const segment of segments) {
    if (segment === ".") {
      continue;
    }
    if (segment === "..") {
      resolved.pop();
      continue;
    }
    resolved.push(segment);
  }

  return resolved.join("/");
}

function readArchiveText(archive: Record<string, Uint8Array>, path: string | null | undefined) {
  if (!path) {
    return null;
  }

  const entry = archive[normalizeArchivePath(path)];
  return entry ? strFromU8(entry) : null;
}

function parseXml(xml: string) {
  try {
    return parseWorkbookXml(xml);
  } catch {
    return null;
  }
}

function serializeXml(document: XMLDocument) {
  return serializeWorkbookXml(document);
}

function getLocalChildren(parent: ParentNode | null | undefined, localName: string) {
  return Array.from(parent?.childNodes ?? []).filter(
    (node): node is Element => node.nodeType === Node.ELEMENT_NODE && (node as Element).localName === localName
  );
}

function removeLocalChildren(parent: ParentNode, localName: string) {
  getLocalChildren(parent, localName).forEach((node) => node.parentNode?.removeChild(node));
}

function getLocalDescendants(parent: ParentNode | null | undefined, localName: string) {
  return Array.from((parent as Element | Document | null | undefined)?.getElementsByTagName("*") ?? []).filter(
    (node) => node.localName === localName
  );
}

function getFirstLocalChild(parent: ParentNode | null | undefined, localName: string) {
  return getLocalChildren(parent, localName)[0] ?? null;
}

function getFirstLocalDescendant(parent: ParentNode | null | undefined, localName: string) {
  return getLocalDescendants(parent, localName)[0] ?? null;
}

function ensureChild(parent: Element, localName: string, namespace = parent.namespaceURI ?? CHART_NS, prefix = "c") {
  const existing = getFirstLocalChild(parent, localName);
  if (existing) {
    return existing;
  }

  const document = parent.ownerDocument;
  const node = document.createElementNS(namespace, `${prefix}:${localName}`);
  parent.appendChild(node);
  return node;
}

function setLeafValue(parent: Element, localName: string, value: string, namespace = parent.namespaceURI ?? CHART_NS, prefix = "c") {
  const node = ensureChild(parent, localName, namespace, prefix);
  node.textContent = value;
  return node;
}

function setBooleanValue(parent: Element, localName: string, value: boolean) {
  const node = ensureChild(parent, localName);
  node.setAttribute("val", value ? "1" : "0");
  return node;
}

function setNumericValue(parent: Element, localName: string, value: number) {
  const node = ensureChild(parent, localName);
  node.setAttribute("val", String(Math.round(value)));
  return node;
}

function unquoteSheetName(value: string) {
  const trimmed = value.trim();
  if (trimmed.startsWith("'") && trimmed.endsWith("'")) {
    return trimmed.slice(1, -1).replace(/''/g, "'");
  }
  return trimmed;
}

function splitSheetReference(reference: string) {
  let bangIndex = -1;
  let quoted = false;
  for (let index = 0; index < reference.length; index += 1) {
    const char = reference[index];
    if (char === "'") {
      quoted = !quoted;
    } else if (char === "!" && !quoted) {
      bangIndex = index;
      break;
    }
  }

  if (bangIndex < 0) {
    return null;
  }

  return {
    range: reference.slice(bangIndex + 1),
    sheetName: unquoteSheetName(reference.slice(0, bangIndex))
  };
}

function parseA1Cell(reference: string) {
  const match = /^\$?([A-Z]+)\$?(\d+)$/i.exec(reference.trim());
  if (!match) {
    return null;
  }

  let col = 0;
  for (const char of match[1].toUpperCase()) {
    col = col * 26 + (char.charCodeAt(0) - 64);
  }

  return {
    col: col - 1,
    row: Number(match[2]) - 1
  };
}

function parseA1Range(reference: string) {
  const [startRef, endRef = startRef] = reference.split(":");
  const start = parseA1Cell(startRef ?? "");
  const end = parseA1Cell(endRef ?? "");
  if (!start || !end) {
    return null;
  }

  return {
    end: {
      col: Math.max(start.col, end.col),
      row: Math.max(start.row, end.row)
    },
    start: {
      col: Math.min(start.col, end.col),
      row: Math.min(start.row, end.row)
    }
  };
}

function formatA1Column(col: number) {
  let current = col + 1;
  let label = "";
  while (current > 0) {
    const remainder = (current - 1) % 26;
    label = String.fromCharCode(65 + remainder) + label;
    current = Math.floor((current - 1) / 26);
  }
  return label;
}

function buildA1RangeFormula(sheetName: string, start: { col: number; row: number }, end: { col: number; row: number }) {
  const escapedSheetName = sheetName.replace(/'/g, "''");
  return `'${escapedSheetName}'!$${formatA1Column(start.col)}$${start.row + 1}:$${formatA1Column(end.col)}$${end.row + 1}`;
}

function resolveReferenceSheet(workbook: Workbook, fallbackSheetIndex: number, formula?: string | null) {
  if (!formula) {
    return {
      range: null,
      sheet: fallbackSheetIndex < workbook.sheetCount ? workbook.getSheet(fallbackSheetIndex) : null,
      sheetName: fallbackSheetIndex < workbook.sheetCount ? workbook.getSheet(fallbackSheetIndex)?.name ?? "" : ""
    };
  }

  const trimmedFormula = formula.trim();
  if (trimmedFormula.length > 0 && !trimmedFormula.includes("!")) {
    try {
      const namedRange = workbook.getNamedRange(trimmedFormula);
      if (typeof namedRange === "string" && namedRange.length > 0 && namedRange !== trimmedFormula) {
        return resolveReferenceSheet(workbook, fallbackSheetIndex, namedRange);
      }
    } catch {
      // Fall back to direct A1 parsing when the workbook has no matching name.
    }
  }

  const split = splitSheetReference(trimmedFormula);
  if (!split) {
    return {
      range: parseA1Range(trimmedFormula),
      sheet: fallbackSheetIndex < workbook.sheetCount ? workbook.getSheet(fallbackSheetIndex) : null,
      sheetName: fallbackSheetIndex < workbook.sheetCount ? workbook.getSheet(fallbackSheetIndex)?.name ?? "" : ""
    };
  }

  try {
    return {
      range: parseA1Range(split.range),
      sheet: workbook.getSheetByName(split.sheetName),
      sheetName: split.sheetName
    };
  } catch {
    return {
      range: parseA1Range(split.range),
      sheet: null,
      sheetName: split.sheetName
    };
  }
}

function resolveReferenceRowPaths(
  workbook: Workbook,
  fallbackSheetIndex: number,
  reference: XlsxChartReference | null | undefined
) {
  if (!reference?.formula) {
    return [] as string[][];
  }

  const resolved = resolveReferenceSheet(workbook, fallbackSheetIndex, reference.formula);
  if (!resolved.sheet || !resolved.range) {
    return [];
  }

  const rows: string[][] = [];
  for (let row = resolved.range.start.row; row <= resolved.range.end.row; row += 1) {
    const parts: string[] = [];
    for (let col = resolved.range.start.col; col <= resolved.range.end.col; col += 1) {
      const calculated = typeof resolved.sheet.getCalculatedValueAt === "function"
        ? resolved.sheet.getCalculatedValueAt(row, col)
        : null;
      const formatted = typeof resolved.sheet.getFormattedValueAt === "function"
        ? resolved.sheet.getFormattedValueAt(row, col)
        : calculated;
      const display = cellValueToDisplay(formatted ?? calculated);
      const numeric = cellValueToNumber(calculated ?? formatted);
      const label = display.length > 0 ? display : (numeric != null ? String(numeric) : "");
      if (label.length > 0) {
        parts.push(label);
      }
    }
    rows.push(parts);
  }
  return rows;
}

function normalizeChartExLegend(raw: unknown): XlsxChartLegend | null {
  if (!raw || typeof raw !== "object") {
    return null;
  }

  const legend = raw as Record<string, unknown>;
  const position = typeof legend.position === "string"
    ? normalizeLegendPosition(String(legend.position))
    : undefined;
  return {
    overlay: typeof legend.overlay === "boolean" ? legend.overlay : undefined,
    position,
    raw: legend
  };
}

function humanizeChartExLayoutLabel(layout: string | undefined) {
  if (!layout) {
    return undefined;
  }
  return layout
    .replace(/([a-z0-9])([A-Z])/g, "$1 $2")
    .replace(/[-_]+/g, " ")
    .trim()
    .replace(/\b\w/g, (match) => match.toUpperCase());
}

function normalizeChartExAxis(raw: unknown): XlsxChartAxis | null {
  if (!raw || typeof raw !== "object") {
    return null;
  }

  const axis = raw as Record<string, unknown>;
  const scaling = axis.scaling && typeof axis.scaling === "object"
    ? axis.scaling as Record<string, unknown>
    : null;
  const numberFormat = axis.numberFormat && typeof axis.numberFormat === "object"
    ? axis.numberFormat as Record<string, unknown>
    : null;

  return {
    delete: typeof axis.hidden === "boolean" ? axis.hidden : undefined,
    id: typeof axis.id === "number" && Number.isFinite(axis.id) ? axis.id : undefined,
    crossId: typeof axis.crossId === "number" && Number.isFinite(axis.crossId) ? axis.crossId : undefined,
    majorGridlines: axis.majorGridlines != null ? true : undefined,
    majorUnit: typeof scaling?.majorUnit === "number" ? scaling.majorUnit : undefined,
    max: typeof scaling?.max === "number" ? scaling.max : undefined,
    min: typeof scaling?.min === "number" ? scaling.min : undefined,
    minorGridlines: axis.minorGridlines != null ? true : undefined,
    minorUnit: typeof scaling?.minorUnit === "number" ? scaling.minorUnit : undefined,
    numberFormat: numberFormat
      ? {
          formatCode: typeof numberFormat.formatCode === "string" ? numberFormat.formatCode : undefined,
          sourceLinked: typeof numberFormat.sourceLinked === "boolean" ? numberFormat.sourceLinked : undefined
        }
      : undefined,
    raw: axis,
    position: typeof axis.position === "string" ? axis.position : undefined,
    tickLabelSkip: typeof axis.tickLabelSkip === "number" ? axis.tickLabelSkip : undefined,
    tickMarkSkip: typeof axis.tickMarkSkip === "number" ? axis.tickMarkSkip : undefined
  };
}

function resolveChartExLayoutChartType(layout: string | undefined) {
  switch (layout) {
    case "boxWhisker":
      return "BoxWhisker";
    case "clusteredColumn":
      return "ColumnClustered";
    case "funnel":
      return "Funnel";
    case "paretoLine":
      return "Line";
    case "regionMap":
      return "RegionMap";
    case "sunburst":
      return "Sunburst";
    case "treemap":
      return "Treemap";
    case "waterfall":
      return "Waterfall";
    default:
      return layout ? `Unsupported(cx:${layout})` : "ColumnClustered";
  }
}

function resolveChartExSeriesLayout(raw: unknown) {
  if (!raw || typeof raw !== "object") {
    return undefined;
  }
  const record = raw as Record<string, unknown>;
  return typeof record.layout === "string"
    ? record.layout
    : typeof record.layoutId === "string"
      ? record.layoutId
      : undefined;
}

function resolveChartExSeriesAxisIds(raw: unknown) {
  if (!raw || typeof raw !== "object") {
    return [];
  }
  const record = raw as Record<string, unknown>;
  if (Array.isArray(record.axisIds)) {
    return record.axisIds.filter((value): value is number => typeof value === "number" && Number.isFinite(value));
  }
  if (Array.isArray(record.axisId)) {
    return record.axisId.flatMap((value) => {
      if (typeof value === "number" && Number.isFinite(value)) {
        return [value];
      }
      if (value && typeof value === "object" && typeof (value as { val?: unknown }).val === "number") {
        return [(value as { val: number }).val];
      }
      return [];
    });
  }
  if (typeof record.axisId === "number" && Number.isFinite(record.axisId)) {
    return [record.axisId];
  }
  return [];
}

function niceHistogramStep(value: number) {
  if (!Number.isFinite(value) || value <= 0) {
    return 1;
  }
  const exponent = Math.floor(Math.log10(value));
  const scale = 10 ** exponent;
  const normalized = value / scale;
  if (normalized <= 1) {
    return scale;
  }
  if (normalized <= 2) {
    return scale * 2;
  }
  if (normalized <= 5) {
    return scale * 5;
  }
  return scale * 10;
}

function formatHistogramBinLabel(lower: number, upper: number, index: number, closedRight: boolean) {
  const leftBracket = closedRight
    ? (index === 0 ? "[" : "(")
    : "[";
  const rightBracket = closedRight ? "]" : ")";
  return `${leftBracket}${Number(lower.toFixed(6))},${Number(upper.toFixed(6))}${rightBracket}`;
}

type ChartExHistogramBin = {
  count: number;
  label: string;
  lower: number;
  upper: number;
};

function buildChartExHistogramBins(values: number[], rawSeries: unknown, sortByFrequency: boolean) {
  if (values.length === 0) {
    return [] as ChartExHistogramBin[];
  }

  const rawRecord = rawSeries && typeof rawSeries === "object" ? rawSeries as Record<string, unknown> : null;
  const layoutProperties = rawRecord?.layoutProperties && typeof rawRecord.layoutProperties === "object"
    ? rawRecord.layoutProperties as Record<string, unknown>
    : null;
  const rawBinning = layoutProperties?.binning && typeof layoutProperties.binning === "object"
    ? layoutProperties.binning as Record<string, unknown>
    : null;
  const minValue = Math.min(...values);
  const maxValue = Math.max(...values);
  const explicitWidth = typeof rawBinning?.binSize === "number" && Number.isFinite(rawBinning.binSize) && rawBinning.binSize > 0
    ? rawBinning.binSize
    : undefined;
  const explicitCount = typeof rawBinning?.binCount === "number" && Number.isFinite(rawBinning.binCount) && rawBinning.binCount > 0
    ? rawBinning.binCount
    : typeof rawBinning?.count === "number" && Number.isFinite(rawBinning.count) && rawBinning.count > 0
      ? rawBinning.count
      : undefined;
  const closedRight = rawBinning?.intervalClosed === "r" || rawBinning?.intervalClosed === "right";
  const mean = values.reduce((sum, value) => sum + value, 0) / values.length;
  const variance = values.reduce((sum, value) => sum + ((value - mean) ** 2), 0) / Math.max(1, values.length);
  const standardDeviation = Math.sqrt(Math.max(0, variance));
  const allIntegers = values.every((value) => Math.abs(value - Math.round(value)) < 1e-9);
  const scottWidth = standardDeviation > 0
    ? (3.49 * standardDeviation) / Math.cbrt(values.length)
    : undefined;
  const fallbackWidth = explicitCount != null
    ? (maxValue - minValue) / Math.max(1, explicitCount)
    : scottWidth ?? ((maxValue - minValue) / Math.max(1, Math.ceil(Math.log2(values.length) + 1)));
  const roughWidth = explicitWidth
    ?? (allIntegers
      ? Math.max(1, Math.ceil(Math.max(fallbackWidth, 1e-6)))
      : niceHistogramStep(Math.max(fallbackWidth, 1e-6)));
  const binWidth = Math.max(roughWidth, 1e-6);
  const start = explicitWidth != null || explicitCount != null
    ? Math.floor(minValue / binWidth) * binWidth
    : minValue;
  const end = Math.max(start + binWidth, start + Math.ceil((maxValue - start) / binWidth) * binWidth);
  const binCount = Math.max(1, Math.ceil((end - start) / binWidth));
  const bins = Array.from({ length: binCount }, (_, index) => {
    const lower = start + binWidth * index;
    const upper = lower + binWidth;
    return {
      count: 0,
      label: formatHistogramBinLabel(lower, upper, index, closedRight),
      lower,
      upper
    } satisfies ChartExHistogramBin;
  });

  values.forEach((value) => {
    if (!Number.isFinite(value)) {
      return;
    }
    const offset = (value - start) / binWidth;
    let binIndex = Math.floor(offset);
    if (closedRight && Math.abs(offset - Math.round(offset)) < 1e-9 && value > start) {
      binIndex -= 1;
    }
    if (value >= end) {
      binIndex = bins.length - 1;
    }
    if (value <= start) {
      binIndex = 0;
    }
    const target = bins[Math.max(0, Math.min(bins.length - 1, binIndex))];
    if (target) {
      target.count += 1;
    }
  });

  if (sortByFrequency) {
    bins.sort((left, right) => (
      right.count - left.count
      || left.lower - right.lower
    ));
  }
  return bins;
}

function buildChartExHistogramSeries(
  series: XlsxChartSeries,
  rawSeries: unknown,
  sortByFrequency: boolean
) {
  const layout = resolveChartExSeriesLayout(rawSeries);
  const rawRecord = rawSeries && typeof rawSeries === "object" ? rawSeries as Record<string, unknown> : null;
  const hasBinning = Boolean(
    layout === "clusteredColumn"
    && rawRecord?.layoutProperties
    && typeof rawRecord.layoutProperties === "object"
    && (rawRecord.layoutProperties as Record<string, unknown>).binning != null
  );
  if (!hasBinning) {
    return series;
  }

  const numericValues = series.values.filter((value): value is number => typeof value === "number" && Number.isFinite(value));
  if (numericValues.length === 0) {
    return series;
  }

  const bins = buildChartExHistogramBins(numericValues, rawSeries, sortByFrequency);
  if (bins.length === 0) {
    return series;
  }

  return {
    ...series,
    categories: bins.map((bin) => bin.label),
    categoriesRef: null,
    raw: {
      ...series.raw,
      chartExHistogramBins: bins,
      chartExSourceValues: numericValues
    },
    values: bins.map((bin) => bin.count)
  };
}

function buildChartExParetoLineSeries(series: XlsxChartSeries, sourceRaw: unknown, index: number) {
  const counts = series.values.map((value) => (
    typeof value === "number" && Number.isFinite(value) ? value : 0
  ));
  const total = counts.reduce((sum, value) => sum + value, 0);
  let running = 0;
  const cumulative = counts.map((value) => {
    running += value;
    return total > 0 ? (running / total) * 100 : 0;
  });
  return {
    ...series,
    id: series.id.replace(/-series-\d+$/, `-series-${index}`),
    color: undefined,
    lineColor: undefined,
    markerColor: undefined,
    markerLineColor: undefined,
    markerSize: 7,
    markerSymbol: "circle",
    name: typeof (sourceRaw as { text?: unknown } | null)?.text === "string"
      ? (sourceRaw as { text: string }).text
      : "Pareto",
    raw: {
      ...(series.raw ?? {}),
      chartExLayout: "paretoLine",
      source: sourceRaw && typeof sourceRaw === "object" ? sourceRaw as Record<string, unknown> : undefined
    },
    values: cumulative
  };
}

function resolveChartExTextFormula(raw: unknown) {
  if (typeof raw === "string" && raw.length > 0) {
    return raw;
  }
  if (!raw || typeof raw !== "object") {
    return undefined;
  }
  const record = raw as Record<string, unknown>;
  if (typeof record.formula === "string" && record.formula.length > 0) {
    return record.formula;
  }
  if (typeof record.text === "string" && record.text.length > 0) {
    return record.text;
  }
  if (typeof record.value === "string" && record.value.length > 0) {
    return record.value;
  }
  return undefined;
}

function resolveChartExTitleText(raw: unknown) {
  if (typeof raw === "string" && raw.length > 0) {
    return raw;
  }
  if (!raw || typeof raw !== "object") {
    return undefined;
  }
  const record = raw as Record<string, unknown>;
  if (typeof record.text === "string" && record.text.length > 0) {
    return record.text;
  }
  const nestedText = record.text && typeof record.text === "object"
    ? resolveChartExTextFormula(record.text)
    : undefined;
  if (nestedText) {
    return nestedText;
  }
  return typeof record.value === "string" && record.value.length > 0 ? record.value : undefined;
}

function resolveChartExFallbackCategoryReference(
  workbook: Workbook,
  fallbackSheetIndex: number,
  valueFormula: string | undefined
) {
  if (!valueFormula) {
    return null;
  }

  const resolved = resolveReferenceSheet(workbook, fallbackSheetIndex, valueFormula);
  if (!resolved.sheet || !resolved.range || resolved.range.start.col <= 0) {
    return null;
  }

  return normalizeChartReference({
    formula: buildA1RangeFormula(
      resolved.sheetName,
      {
        col: resolved.range.start.col - 1,
        row: resolved.range.start.row
      },
      {
        col: resolved.range.start.col - 1,
        row: resolved.range.end.row
      }
    )
  });
}

function normalizeChartExSeries(
  workbook: Workbook,
  workbookSheetIndex: number,
  chartId: string,
  raw: unknown,
  dataById: Map<number, Record<string, unknown>>,
  index: number,
  chartType?: XlsxChart["chartType"]
): XlsxChartSeries {
  const series = raw && typeof raw === "object" ? raw as Record<string, unknown> : {};
  const dataId = typeof series.dataId === "number" ? series.dataId : null;
  const dataEntry = dataId != null ? dataById.get(dataId) ?? null : null;
  const dimensions = Array.isArray(dataEntry?.dimensions)
    ? dataEntry.dimensions.filter((value): value is Record<string, unknown> => Boolean(value && typeof value === "object"))
    : [];
  const categoryDimension = dimensions.find((dimension) => dimension.dimType === "cat")
    ?? dimensions.find((dimension) => dimension.dimType === "name")
    ?? null;
  const valueDimension = dimensions.find((dimension) => (
    dimension.dimType === "val"
    || dimension.dimType === "y"
    || dimension.dimType === "colorVal"
    || dimension.dimType === "size"
  ))
    ?? dimensions.find((dimension) => dimension !== categoryDimension)
    ?? categoryDimension;
  const categoryDimensionFormula = typeof categoryDimension?.formula === "string" ? categoryDimension.formula : undefined;
  const valueDimensionFormula = typeof valueDimension?.formula === "string" ? valueDimension.formula : undefined;
  const fallbackCategoryRef = (
    (chartType === "Sunburst" || chartType === "Treemap")
    && !categoryDimension
    && typeof valueDimensionFormula === "string"
  )
    ? resolveChartExFallbackCategoryReference(workbook, workbookSheetIndex, valueDimensionFormula)
    : null;
  const categoriesRef = categoryDimension
    ? normalizeChartReference({
        formula: categoryDimensionFormula
      })
    : fallbackCategoryRef;
  const valuesRef = valueDimension
    ? normalizeChartReference({
        formula: valueDimensionFormula
      })
    : null;
  const isCategoricalMap = chartType === "RegionMap" && valueDimension?.dimType === "colorStr";
  const resolvedValueCells = resolveReferenceValues(workbook, workbookSheetIndex, valuesRef, isCategoricalMap ? "category" : "value");
  const values = resolvedValueCells.map((value) => (
    typeof value === "number" && Number.isFinite(value) ? value : null
  ));
  const colorStrings = isCategoricalMap
    ? resolvedValueCells.map((value) => {
        if (typeof value === "string") {
          const trimmed = value.trim();
          return trimmed.length > 0 ? trimmed : null;
        }
        if (typeof value === "number" && Number.isFinite(value)) {
          return String(value);
        }
        return null;
      })
    : [];
  const categoryRows = chartType === "RegionMap"
    ? resolveReferenceRowPaths(workbook, workbookSheetIndex, categoriesRef)
    : [];
  const categories = categoryRows.length === resolvedValueCells.length && categoryRows.length > 0
    ? categoryRows.map((parts) => parts[0] ?? "")
    : resolveReferenceValues(workbook, workbookSheetIndex, categoriesRef, "category");
  const hierarchyCategories = (
    chartType === "Sunburst" || chartType === "Treemap"
  )
    ? resolveReferenceRowPaths(workbook, workbookSheetIndex, categoriesRef)
    : [];
  const seriesTextFormula = resolveChartExTextFormula(series.text);
  const shapeProperties = series.shapeProperties && typeof series.shapeProperties === "object"
    ? series.shapeProperties as Record<string, unknown>
    : undefined;
  const rawFillColor = typeof shapeProperties?.solidFillHex === "string"
    ? normalizeHexColor(shapeProperties.solidFillHex)
    : null;
  const rawLineColor = typeof shapeProperties?.lineColorHex === "string"
    ? normalizeHexColor(shapeProperties.lineColorHex)
    : null;

  return {
    bubbleSizeRef: null,
    bubbleSizes: [],
    categories,
    categoriesRef,
    color: rawFillColor ?? undefined,
    dataPoints: Array.isArray(series.dataPoints) ? series.dataPoints : [],
    dataPointStyles: undefined,
    formatIdx: typeof series.formatIdx === "number" ? series.formatIdx : undefined,
    hidden: typeof series.hidden === "boolean" ? series.hidden : undefined,
    id: `${chartId}-series-${index}`,
    invertIfNegative: undefined,
    lineColor: rawLineColor ?? rawFillColor ?? undefined,
    lineWidthPx: typeof shapeProperties?.lineWidth === "number"
      ? Math.max(1, Number(shapeProperties.lineWidth) / EMU_PER_PIXEL)
      : undefined,
    marker: undefined,
    markerColor: rawFillColor ?? undefined,
    markerLineColor: rawLineColor ?? rawFillColor ?? undefined,
    markerSize: undefined,
    markerSymbol: undefined,
    name: typeof series.text === "string"
      ? series.text
      : seriesTextFormula
        ? resolveSeriesName(workbook, workbookSheetIndex, seriesTextFormula)
      : undefined,
    negativeColor: undefined,
    negativeLineColor: undefined,
    raw: {
      ...series,
      chartExColorStrings: colorStrings,
      chartExHierarchyCategories: hierarchyCategories,
      data: dataEntry,
      dimType: typeof valueDimension?.dimType === "string" ? valueDimension.dimType : undefined
    },
    shapeProperties,
    smooth: undefined,
    values,
    valuesRef
  };
}

function collapseChartExPointSeries(chartType: XlsxChart["chartType"], series: XlsxChartSeries[]) {
  if (chartType !== "Funnel" && chartType !== "Waterfall") {
    if (
      (chartType === "Sunburst" || chartType === "Treemap")
      && series.length > 1
      && series.every((entry) => {
        const raw = entry.raw && typeof entry.raw === "object" ? entry.raw as Record<string, unknown> : null;
        return raw?.dimType === "size";
      })
    ) {
      const primarySeries = series.find((entry) => entry.hidden !== true) ?? series[0] ?? null;
      if (!primarySeries) {
        return series;
      }
      return [
        {
          ...primarySeries,
          dataPoints: [],
          hidden: false
        }
      ];
    }
    return series;
  }

  const primarySeries = series.find((entry) => entry.hidden !== true) ?? series[0] ?? null;
  if (!primarySeries) {
    return series;
  }

  return [
    {
      ...primarySeries,
      categories: [],
      categoriesRef: null,
      dataPoints: [],
      hidden: false
    }
  ];
}

function normalizeChartExChart(
  workbook: Workbook,
  workbookSheetIndex: number,
  visibleSheetIndex: number,
  raw: unknown,
  index: number,
  themePalette?: XlsxThemePalette | null
): XlsxChart {
  const drawing = raw && typeof raw === "object" ? raw as Record<string, unknown> : {};
  const chart = drawing.chartEx && typeof drawing.chartEx === "object"
    ? drawing.chartEx as Record<string, unknown>
    : {};
  const plotArea = chart.plotArea && typeof chart.plotArea === "object"
    ? chart.plotArea as Record<string, unknown>
    : {};
  const rawSeries = Array.isArray(plotArea.series) ? plotArea.series : [];
  const seriesLayouts = rawSeries.map(resolveChartExSeriesLayout);
  const dataEntries = Array.isArray(chart.data) ? chart.data : [];
  const dataById = new Map<number, Record<string, unknown>>();
  dataEntries.forEach((entry) => {
    if (!entry || typeof entry !== "object") {
      return;
    }
    const record = entry as Record<string, unknown>;
    if (typeof record.id === "number") {
      dataById.set(record.id, record);
    }
  });
  const axes = Array.isArray(plotArea.axes)
    ? plotArea.axes.map(normalizeChartExAxis).filter((value): value is XlsxChartAxis => Boolean(value))
    : [];
  const primaryLayout = typeof chart.layout === "string"
    ? chart.layout
    : seriesLayouts.find((value): value is string => typeof value === "string" && value.length > 0);
  const fallbackTitle = humanizeChartExLayoutLabel(primaryLayout);
  const chartTitle = resolveChartExTitleText(chart.title) ?? (chart.title != null ? "Chart Title" : fallbackTitle);
  const chartType = resolveChartExLayoutChartType(primaryLayout);
  const normalizedSeries = rawSeries.map((entry, seriesIndex) => (
    normalizeChartExSeries(workbook, workbookSheetIndex, `chart-ex-${workbookSheetIndex}-${index}`, entry, dataById, seriesIndex, chartType)
  ));
  const clusteredColumnSeriesIndex = seriesLayouts.findIndex((layout) => layout === "clusteredColumn");
  const hasParetoLine = seriesLayouts.includes("paretoLine");
  const clusteredColumnAxisIds = clusteredColumnSeriesIndex >= 0
    ? resolveChartExSeriesAxisIds(rawSeries[clusteredColumnSeriesIndex])
    : [];
  const paretoLineSeriesIndex = seriesLayouts.findIndex((layout) => layout === "paretoLine");
  const paretoLineAxisIds = paretoLineSeriesIndex >= 0
    ? resolveChartExSeriesAxisIds(rawSeries[paretoLineSeriesIndex])
    : [];
  const primaryHistogramSeries = clusteredColumnSeriesIndex >= 0
    ? buildChartExHistogramSeries(normalizedSeries[clusteredColumnSeriesIndex] ?? normalizedSeries[0], rawSeries[clusteredColumnSeriesIndex], hasParetoLine)
    : null;
  const synthesizedParetoSeries = (
    hasParetoLine
    && primaryHistogramSeries
    && primaryHistogramSeries.values.length > 0
  )
    ? buildChartExParetoLineSeries(primaryHistogramSeries, rawSeries[paretoLineSeriesIndex], paretoLineSeriesIndex)
    : null;
  const resolvedSeries = synthesizedParetoSeries
    ? [primaryHistogramSeries!, synthesizedParetoSeries]
    : primaryHistogramSeries
      ? [
          primaryHistogramSeries,
          ...normalizedSeries.filter((_, seriesIndex) => seriesIndex !== clusteredColumnSeriesIndex)
        ]
      : collapseChartExPointSeries(chartType, normalizedSeries);
  const resolvedChartType = primaryHistogramSeries ? "ColumnClustered" : chartType;
  const resolvedGapWidth = primaryHistogramSeries ? 0 : undefined;
  const typeGroups = synthesizedParetoSeries
    ? [
        {
          axisIds: clusteredColumnAxisIds,
          chartType: "ColumnClustered",
          gapWidth: 0,
          raw: {
            gapWidth: 0,
            layout: "clusteredColumn"
          },
          series: [primaryHistogramSeries!]
        },
        {
          axisIds: paretoLineAxisIds,
          chartType: "Line",
          raw: {
            layout: "paretoLine"
          },
          series: [synthesizedParetoSeries]
        }
      ]
    : [];
  const normalizedChart: XlsxChart = {
    anchor: normalizeChartAnchor(drawing.anchor),
    autoTitleDeleted: undefined,
    axes,
    axisLabelColor: undefined,
    axisLineColor: undefined,
    categoryAxis: axes[0] ?? null,
    chartAreaBorderColor: undefined,
    chartAreaFillColor: undefined,
    chartColorPalette: undefined,
    chartColorPaletteOffset: undefined,
    chartExLayout: primaryLayout,
    chartPath: undefined,
    chartStyleId: undefined,
    chartType: resolvedChartType,
    dataLabels: rawSeries.length > 0 && rawSeries[0] && typeof rawSeries[0] === "object"
      ? normalizeChartDataLabels((rawSeries[0] as Record<string, unknown>).dataLabels)
      : null,
    displayBlanksAs: undefined,
    editable: true,
    firstSliceAngle: undefined,
    fontFamily: undefined,
    gapWidth: resolvedGapWidth,
    holeSize: undefined,
    id: `chart-ex-${workbookSheetIndex}-${index}`,
    is3d: undefined,
    legend: normalizeChartExLegend(chart.legend),
    name: typeof drawing.name === "string" ? drawing.name : chartTitle,
    overlap: undefined,
    plotVisibleOnly: undefined,
    raw: { ...chart, officeSourceSeries: normalizedSeries },
    radarStyle: undefined,
    scatterStyle: undefined,
    roundedCorners: undefined,
    shape3d: undefined,
    seriesAxis: null,
    series: resolvedSeries,
    sheetIndex: visibleSheetIndex,
    showDlblsOverMax: undefined,
    sideWall: null,
    backWall: null,
    bubbleScale: undefined,
    bubble3d: undefined,
    floor: null,
    surfaceMaterial: undefined,
    textColor: undefined,
    title: chartTitle,
    titleColor: undefined,
    titleFontFamily: undefined,
    typeGroups,
    valueAxis: axes.find((axis) => axis.numberFormat || axis.majorGridlines) ?? axes[1] ?? null,
    varyColors: typeof chart.valueColors === "boolean" ? chart.valueColors : undefined,
    view3d: undefined,
    wireframe: undefined,
    workbookSheetIndex,
    zIndex: Array.isArray(drawing.drawingPath) && typeof drawing.drawingPath[0] === "number"
      ? drawing.drawingPath[0] + 1
      : index + 1
  };

  applyBuiltinChartDefaults(normalizedChart, themePalette);
  return normalizedChart;
}

function cellValueToNumber(value: unknown): number | null {
  if (typeof value === "number" && Number.isFinite(value)) {
    return value;
  }
  if (value && typeof value === "object") {
    if ((value as { is_empty?: boolean }).is_empty) {
      return null;
    }
    if (typeof (value as { toJs?: () => unknown }).toJs === "function") {
      const primitive = (value as { toJs: () => unknown }).toJs();
      if (primitive == null || typeof primitive !== "object") return cellValueToNumber(primitive);
    }
    const candidates: unknown[] = [];
    if (typeof (value as { asText?: () => unknown }).asText === "function") {
      candidates.push((value as { asText: () => unknown }).asText());
    }
    if (typeof (value as { asNumber?: () => unknown }).asNumber === "function") {
      candidates.push((value as { asNumber: () => unknown }).asNumber());
    }
    if (typeof (value as { toString?: () => unknown }).toString === "function") {
      candidates.push((value as { toString: () => unknown }).toString());
    }

    for (const candidate of candidates) {
      if (typeof candidate === "number" && Number.isFinite(candidate)) {
        return candidate;
      }
      if (typeof candidate === "string") {
        return cellValueToNumber(candidate);
      }
    }
  }
  if (typeof value === "string") {
    const stripped = value.replace(/,/g, "").trim();
    if (!stripped) return null;
    const parsed = Number(stripped);
    return Number.isFinite(parsed) ? parsed : null;
  }
  return null;
}

function cellValueToDisplay(value: unknown) {
  if (value === null || value === undefined) {
    return "";
  }
  if (typeof value === "string") {
    return value;
  }
  if (typeof value === "number" || typeof value === "boolean") {
    return String(value);
  }
  if (value && typeof value === "object") {
    if ((value as { is_empty?: boolean }).is_empty) {
      return "";
    }
    const candidates: unknown[] = [];
    if (typeof (value as { asText?: () => unknown }).asText === "function") {
      candidates.push((value as { asText: () => unknown }).asText());
    }
    if (typeof (value as { toJs?: () => unknown }).toJs === "function") {
      candidates.push((value as { toJs: () => unknown }).toJs());
    }
    if (typeof (value as { toString?: () => unknown }).toString === "function") {
      candidates.push((value as { toString: () => unknown }).toString());
    }

    for (const candidate of candidates) {
      if (candidate === null || candidate === undefined) {
        continue;
      }
      if (typeof candidate === "string") {
        return candidate;
      }
      return String(candidate);
    }
  }
  return String(value);
}

function resolveReferenceValues(
  workbook: Workbook,
  fallbackSheetIndex: number,
  reference: XlsxChartReference | null | undefined,
  mode: "category" | "value"
): Array<number | string | null> {
  if (!reference?.formula) {
    return reference?.values ?? [];
  }

  const resolved = resolveReferenceSheet(workbook, fallbackSheetIndex, reference.formula);
  if (!resolved.sheet || !resolved.range) {
    return reference.values ?? [];
  }

  const values: Array<number | string | null> = [];
  for (let row = resolved.range.start.row; row <= resolved.range.end.row; row += 1) {
    for (let col = resolved.range.start.col; col <= resolved.range.end.col; col += 1) {
      const calculated = typeof resolved.sheet.getCalculatedValueAt === "function"
        ? resolved.sheet.getCalculatedValueAt(row, col)
        : null;
      const formatted = typeof resolved.sheet.getFormattedValueAt === "function"
        ? resolved.sheet.getFormattedValueAt(row, col)
        : calculated;
      if (mode === "value") {
        values.push(cellValueToNumber(calculated ?? formatted));
      } else {
        const display = cellValueToDisplay(formatted ?? calculated);
        const numeric = cellValueToNumber(calculated ?? formatted);
        values.push(display.length > 0 ? display : (numeric !== null ? numeric : null));
      }
    }
  }

  return values;
}

function resolveSeriesName(workbook: Workbook, fallbackSheetIndex: number, rawName: unknown) {
  if (typeof rawName !== "string" || !rawName) {
    return undefined;
  }

  const resolved = resolveReferenceSheet(workbook, fallbackSheetIndex, rawName);
  if (!resolved.sheet || !resolved.range) {
    return rawName;
  }

  const value = typeof resolved.sheet.getFormattedValueAt === "function"
    ? resolved.sheet.getFormattedValueAt(resolved.range.start.row, resolved.range.start.col)
    : null;
  const display = cellValueToDisplay(value);
  return display || rawName;
}

function normalizeChartReference(raw: unknown): XlsxChartReference | null {
  if (!raw || typeof raw !== "object") {
    return null;
  }

  const record = raw as Record<string, unknown>;
  const values = Array.isArray(record.numbers)
    ? record.numbers
    : Array.isArray(record.strings)
      ? record.strings
      : undefined;
  return {
    formula: typeof record.formula === "string" ? record.formula : undefined,
    refType: typeof record.refType === "string" ? record.refType : undefined,
    values: values as Array<number | string | null> | undefined
  };
}

function normalizeChartAxis(raw: unknown): XlsxChartAxis | null {
  if (!raw || typeof raw !== "object") {
    return null;
  }

  const rawAxis = raw as Record<string, unknown>;
  const axis = rawAxis.axis && typeof rawAxis.axis === "object"
    ? rawAxis.axis as Record<string, unknown>
    : rawAxis;
  const numberFormat = axis.numberFormat && typeof axis.numberFormat === "object"
    ? axis.numberFormat as Record<string, unknown>
    : null;

  return {
    crossId: typeof rawAxis.crossId === "number" && Number.isFinite(rawAxis.crossId) ? rawAxis.crossId : undefined,
    crosses: typeof axis.crosses === "string" ? axis.crosses : undefined,
    crossBetween: typeof axis.crossBetween === "string" ? axis.crossBetween : undefined,
    delete: typeof axis.delete === "boolean" ? axis.delete : undefined,
    id: typeof rawAxis.id === "number" && Number.isFinite(rawAxis.id) ? rawAxis.id : undefined,
    labelPosition: typeof axis.labelPosition === "string" ? axis.labelPosition : undefined,
    logBase: typeof axis.logBase === "number" ? axis.logBase : undefined,
    orientation: typeof axis.orientation === "string" ? axis.orientation : undefined,
    majorUnit: typeof axis.majorUnit === "number" ? axis.majorUnit : undefined,
    max: typeof axis.maximum === "number" ? axis.maximum : undefined,
    min: typeof axis.minimum === "number" ? axis.minimum : undefined,
    majorGridlines: typeof axis.majorGridlines === "boolean" ? axis.majorGridlines : undefined,
    majorTickMark: typeof axis.majorTickMark === "string" ? axis.majorTickMark : undefined,
    minorUnit: typeof axis.minorUnit === "number" ? axis.minorUnit : undefined,
    minorGridlines: typeof axis.minorGridlines === "boolean" ? axis.minorGridlines : undefined,
    minorTickMark: typeof axis.minorTickMark === "string" ? axis.minorTickMark : undefined,
    numberFormat: numberFormat ? {
      formatCode: typeof numberFormat.formatCode === "string" ? numberFormat.formatCode : undefined,
      sourceLinked: typeof numberFormat.sourceLinked === "boolean" ? numberFormat.sourceLinked : undefined
    } : undefined,
    position: typeof axis.position === "string" ? axis.position : undefined,
    raw: axis,
    shapeProperties: axis.shapeProperties && typeof axis.shapeProperties === "object"
      ? axis.shapeProperties as Record<string, unknown>
      : undefined,
    tickLabelSkip: typeof axis.tickLabelSkip === "number" && Number.isFinite(axis.tickLabelSkip) ? axis.tickLabelSkip : undefined,
    tickMarkSkip: typeof axis.tickMarkSkip === "number" && Number.isFinite(axis.tickMarkSkip) ? axis.tickMarkSkip : undefined
  };
}

function mergeChartAxis(target: XlsxChartAxis | null | undefined, patch: Partial<XlsxChartAxis> | null | undefined) {
  if (!patch) {
    return target ?? null;
  }
  return {
    ...(target ?? {}),
    ...patch
  };
}

function readChartAxisFromXml(axisNode: Element | null, themePalette?: XlsxThemePalette | null): Partial<XlsxChartAxis> | null {
  if (!axisNode) {
    return null;
  }

  const numFmt = getFirstLocalChild(axisNode, "numFmt");
  const scalingNode = getFirstLocalChild(axisNode, "scaling");
  return {
    crossId: readChartNumericAttribute(axisNode, "crossAx"),
    crosses: getFirstLocalChild(axisNode, "crosses")?.getAttribute("val") ?? undefined,
    crossBetween: getFirstLocalChild(axisNode, "crossBetween")?.getAttribute("val") ?? undefined,
    delete: getFirstLocalChild(axisNode, "delete")?.getAttribute("val") === "1"
      ? true
      : getFirstLocalChild(axisNode, "delete")?.getAttribute("val") === "0"
        ? false
        : undefined,
    id: readChartNumericAttribute(axisNode, "axId"),
    labelPosition: getFirstLocalChild(axisNode, "tickLblPos")?.getAttribute("val") ?? undefined,
    logBase: readChartNumericAttribute(getFirstLocalChild(axisNode, "scaling"), "logBase"),
    orientation: getFirstLocalChild(scalingNode ?? axisNode, "orientation")?.getAttribute("val") ?? undefined,
    majorGridlines: Boolean(getFirstLocalChild(axisNode, "majorGridlines")),
    majorGridlineColor: (() => {
      const style = resolveChartLineStyle(getFirstLocalChild(getFirstLocalChild(axisNode, "majorGridlines"), "spPr"), themePalette);
      return style.hidden ? "transparent" : style.color ?? undefined;
    })(),
    majorTickMark: getFirstLocalChild(axisNode, "majorTickMark")?.getAttribute("val") ?? undefined,
    majorUnit: readChartNumericAttribute(axisNode, "majorUnit"),
    max: readChartNumericAttribute(scalingNode, "max"),
    min: readChartNumericAttribute(scalingNode, "min"),
    minorGridlines: Boolean(getFirstLocalChild(axisNode, "minorGridlines")),
    minorTickMark: getFirstLocalChild(axisNode, "minorTickMark")?.getAttribute("val") ?? undefined,
    minorUnit: readChartNumericAttribute(axisNode, "minorUnit"),
    numberFormat: numFmt
      ? {
          formatCode: numFmt.getAttribute("formatCode") ?? undefined,
          sourceLinked: numFmt.getAttribute("sourceLinked") === "1"
            ? true
            : numFmt.getAttribute("sourceLinked") === "0"
              ? false
              : undefined
        }
      : undefined,
    position: getFirstLocalChild(axisNode, "axPos")?.getAttribute("val") ?? undefined,
    tickLabelSkip: readChartNumericAttribute(axisNode, "tickLblSkip"),
    tickMarkSkip: readChartNumericAttribute(axisNode, "tickMarkSkip")
  };
}

function readChartWallFromXml(wallNode: Element | null, themePalette?: XlsxThemePalette | null): XlsxChartWall | null {
  if (!wallNode) {
    return null;
  }
  const shapeProperties = getFirstLocalChild(wallNode, "spPr");
  const lineStyle = resolveChartLineStyle(shapeProperties, themePalette);
  return {
    fillColor: resolveChartFillColor(shapeProperties, themePalette) ?? undefined,
    hidden: shapeProperties ? getFirstLocalChild(shapeProperties, "noFill") != null : undefined,
    lineColor: lineStyle.color ?? undefined,
    thickness: readChartNumericAttribute(wallNode, "thickness")
  };
}

function normalizeChartDataLabels(raw: unknown): XlsxChartDataLabels | null {
  if (!raw || typeof raw !== "object") {
    return null;
  }

  const labels = raw as Record<string, unknown>;
  const pointLabels = Array.isArray(labels.pointLabels)
    ? (() => {
        const normalized: XlsxChartPointDataLabel[] = [];
        for (const entry of labels.pointLabels) {
          if (!entry || typeof entry !== "object") {
            continue;
          }
          const point = entry as Record<string, unknown>;
          const index = typeof point.index === "number" && Number.isFinite(point.index)
            ? point.index
            : null;
          if (index == null) {
            continue;
          }

          const nextPoint: XlsxChartPointDataLabel = { index };
          if (typeof point.deleted === "boolean") {
            nextPoint.deleted = point.deleted;
          }
          if (typeof point.fontSizePt === "number" && Number.isFinite(point.fontSizePt)) {
            nextPoint.fontSizePt = point.fontSizePt;
          }
          if (typeof point.showBubbleSize === "boolean") {
            nextPoint.showBubbleSize = point.showBubbleSize;
          }
          if (typeof point.showCategoryName === "boolean") {
            nextPoint.showCategoryName = point.showCategoryName;
          }
          if (typeof point.showPercent === "boolean") {
            nextPoint.showPercent = point.showPercent;
          }
          if (typeof point.showSeriesName === "boolean") {
            nextPoint.showSeriesName = point.showSeriesName;
          }
          if (typeof point.showValue === "boolean") {
            nextPoint.showValue = point.showValue;
          }
          if (typeof point.x === "number" && Number.isFinite(point.x)) {
            nextPoint.x = point.x;
          }
          if (typeof point.y === "number" && Number.isFinite(point.y)) {
            nextPoint.y = point.y;
          }
          normalized.push(nextPoint);
        }
        return normalized;
      })()
    : undefined;
  return {
    pointLabels: pointLabels && pointLabels.length > 0 ? pointLabels : undefined,
    raw: labels,
    showBubbleSize: typeof labels.showBubbleSize === "boolean" ? labels.showBubbleSize : undefined,
    showCategoryName: typeof (labels.showCategoryName ?? labels.visibilityCategoryName) === "boolean"
      ? Boolean(labels.showCategoryName ?? labels.visibilityCategoryName)
      : undefined,
    showLegendKey: typeof labels.showLegendKey === "boolean" ? labels.showLegendKey : undefined,
    showPercent: typeof labels.showPercent === "boolean" ? labels.showPercent : undefined,
    showSeriesName: typeof (labels.showSeriesName ?? labels.visibilitySeriesName) === "boolean"
      ? Boolean(labels.showSeriesName ?? labels.visibilitySeriesName)
      : undefined,
    showValue: typeof (labels.showValue ?? labels.visibilityValue) === "boolean"
      ? Boolean(labels.showValue ?? labels.visibilityValue)
      : undefined
  };
}

function normalizeChartAnchor(raw: unknown): XlsxImageAnchor {
  if (!raw || typeof raw !== "object") {
    return {
      kind: "two-cell",
      from: { col: 0, colOffsetEmu: 0, row: 0, rowOffsetEmu: 0 },
      to: { col: 8, colOffsetEmu: 0, row: 15, rowOffsetEmu: 0 }
    };
  }

  const anchor = raw as Record<string, unknown>;
  const from = anchor.from && typeof anchor.from === "object"
    ? anchor.from as Record<string, unknown>
    : null;

  if (anchor.type === "oneCell") {
    return {
      from: {
        col: typeof from?.col === "number" ? from.col : 0,
        colOffsetEmu: typeof from?.colOffsetEmu === "number" ? from.colOffsetEmu : 0,
        row: typeof from?.row === "number" ? from.row : 0,
        rowOffsetEmu: typeof from?.rowOffsetEmu === "number" ? from.rowOffsetEmu : 0
      },
      kind: "one-cell",
      sizeEmu: {
        cx: typeof anchor.widthEmu === "number" ? anchor.widthEmu : 0,
        cy: typeof anchor.heightEmu === "number" ? anchor.heightEmu : 0
      }
    };
  }

  if (anchor.type === "absolute") {
    return {
      kind: "absolute",
      positionEmu: {
        x: typeof anchor.xEmu === "number" ? anchor.xEmu : 0,
        y: typeof anchor.yEmu === "number" ? anchor.yEmu : 0
      },
      sizeEmu: {
        cx: typeof anchor.widthEmu === "number" ? anchor.widthEmu : 0,
        cy: typeof anchor.heightEmu === "number" ? anchor.heightEmu : 0
      }
    };
  }

  const to = anchor.to && typeof anchor.to === "object"
    ? anchor.to as Record<string, unknown>
    : null;
  const fromColValue = from?.col;
  const fromColOffsetValue = from?.colOffsetEmu;
  const fromRowValue = from?.row;
  const fromRowOffsetValue = from?.rowOffsetEmu;
  const toColValue = to?.col;
  const toColOffsetValue = to?.colOffsetEmu;
  const toRowValue = to?.row;
  const toRowOffsetValue = to?.rowOffsetEmu;
  const fromCol = typeof fromColValue === "number" ? fromColValue : 0;
  const fromColOffsetEmu = typeof fromColOffsetValue === "number" ? fromColOffsetValue : 0;
  const fromRow = typeof fromRowValue === "number" ? fromRowValue : 0;
  const fromRowOffsetEmu = typeof fromRowOffsetValue === "number" ? fromRowOffsetValue : 0;
  const rawToCol = typeof toColValue === "number" ? toColValue : 0;
  const rawToColOffsetEmu = typeof toColOffsetValue === "number" ? toColOffsetValue : 0;
  const rawToRow = typeof toRowValue === "number" ? toRowValue : 0;
  const rawToRowOffsetEmu = typeof toRowOffsetValue === "number" ? toRowOffsetValue : 0;
  return {
    kind: "two-cell",
    from: {
      col: fromCol,
      colOffsetEmu: fromColOffsetEmu,
      row: fromRow,
      rowOffsetEmu: fromRowOffsetEmu
    },
    to: {
      col: rawToCol,
      colOffsetEmu: rawToColOffsetEmu,
      row: rawToRow,
      rowOffsetEmu: rawToRowOffsetEmu
    }
  };
}

function parseMarkerNode(node: Element | null) {
  if (!node) {
    return null;
  }

  const col = Number(getFirstLocalChild(node, "col")?.textContent ?? Number.NaN);
  const row = Number(getFirstLocalChild(node, "row")?.textContent ?? Number.NaN);
  const colOffsetEmu = Number(getFirstLocalChild(node, "colOff")?.textContent ?? 0);
  const rowOffsetEmu = Number(getFirstLocalChild(node, "rowOff")?.textContent ?? 0);

  if (!Number.isFinite(col) || !Number.isFinite(row)) {
    return null;
  }

  return {
    col: Math.max(0, Math.round(col)),
    colOffsetEmu: Number.isFinite(colOffsetEmu) ? Math.max(0, Math.round(colOffsetEmu)) : 0,
    row: Math.max(0, Math.round(row)),
    rowOffsetEmu: Number.isFinite(rowOffsetEmu) ? Math.max(0, Math.round(rowOffsetEmu)) : 0
  };
}

function parseChartAnchorNode(anchorNode: Element): XlsxImageAnchor | null {
  if (anchorNode.localName === "twoCellAnchor") {
    const from = parseMarkerNode(getFirstLocalChild(anchorNode, "from"));
    const to = parseMarkerNode(getFirstLocalChild(anchorNode, "to"));
    return from && to ? { from, kind: "two-cell", to } : null;
  }

  if (anchorNode.localName === "oneCellAnchor") {
    const from = parseMarkerNode(getFirstLocalChild(anchorNode, "from"));
    const ext = getFirstLocalChild(anchorNode, "ext");
    const cx = Number(ext?.getAttribute("cx") ?? Number.NaN);
    const cy = Number(ext?.getAttribute("cy") ?? Number.NaN);
    return from && Number.isFinite(cx) && Number.isFinite(cy)
      ? {
          from,
          kind: "one-cell",
          sizeEmu: {
            cx: Math.max(0, Math.round(cx)),
            cy: Math.max(0, Math.round(cy))
          }
        }
      : null;
  }

  const pos = getFirstLocalChild(anchorNode, "pos");
  const ext = getFirstLocalChild(anchorNode, "ext");
  const x = Number(pos?.getAttribute("x") ?? Number.NaN);
  const y = Number(pos?.getAttribute("y") ?? Number.NaN);
  const cx = Number(ext?.getAttribute("cx") ?? Number.NaN);
  const cy = Number(ext?.getAttribute("cy") ?? Number.NaN);
  return Number.isFinite(x) && Number.isFinite(y) && Number.isFinite(cx) && Number.isFinite(cy)
    ? {
        kind: "absolute",
        positionEmu: {
          x: Math.round(x),
          y: Math.round(y)
        },
        sizeEmu: {
          cx: Math.max(0, Math.round(cx)),
          cy: Math.max(0, Math.round(cy))
        }
      }
    : null;
}

function isCollapsedChartAnchor(anchor: XlsxImageAnchor) {
  if (anchor.kind !== "two-cell") {
    return false;
  }

  const collapsedWidth = anchor.to.col < anchor.from.col
    || (anchor.to.col === anchor.from.col && anchor.to.colOffsetEmu <= anchor.from.colOffsetEmu);
  const collapsedHeight = anchor.to.row < anchor.from.row
    || (anchor.to.row === anchor.from.row && anchor.to.rowOffsetEmu <= anchor.from.rowOffsetEmu);
  return collapsedWidth || collapsedHeight;
}

function normalizeChartSeries(
  workbook: Workbook,
  workbookSheetIndex: number,
  chartId: string,
  raw: unknown,
  index: number
): XlsxChartSeries {
  const series = raw && typeof raw === "object" ? raw as Record<string, unknown> : {};
  const categoriesRef = normalizeChartReference(series.categories);
  const valuesRef = normalizeChartReference(series.values);
  const shapeProperties = series.shapeProperties && typeof series.shapeProperties === "object"
    ? series.shapeProperties as Record<string, unknown>
    : undefined;
  const rawFillColor = typeof shapeProperties?.solidFillHex === "string"
    ? normalizeHexColor(shapeProperties.solidFillHex)
    : null;
  const rawLineColor = typeof shapeProperties?.lineColorHex === "string"
    ? normalizeHexColor(shapeProperties.lineColorHex)
    : null;
  const bubbleSizeRef = normalizeChartReference(series.bubbleSize ?? series.bubbleSizes ?? series.bubbles);
  const categories = resolveReferenceValues(workbook, workbookSheetIndex, categoriesRef, "category");

  return {
    bubbleSizeRef,
    bubbleSizes: resolveReferenceValues(workbook, workbookSheetIndex, bubbleSizeRef, "value").map((value) => (
      typeof value === "number" && Number.isFinite(value) ? value : null
    )),
    categories,
    categoriesRef,
    color: rawFillColor ?? undefined,
    dataPoints: Array.isArray(series.dataPoints) ? series.dataPoints : [],
    dataPointStyles: undefined,
    id: `${chartId}-series-${index}`,
    invertIfNegative: typeof series.invertIfNegative === "boolean" ? series.invertIfNegative : undefined,
    lineColor: rawLineColor ?? rawFillColor ?? undefined,
    lineWidthPx: typeof shapeProperties?.lineWidth === "number"
      ? Math.max(1, Number(shapeProperties.lineWidth) / EMU_PER_PIXEL)
      : undefined,
    marker: series.marker && typeof series.marker === "object" ? series.marker as Record<string, unknown> : undefined,
    markerColor: undefined,
    markerLineColor: undefined,
    markerSize: series.marker && typeof series.marker === "object" && typeof (series.marker as Record<string, unknown>).size === "number"
      ? Number((series.marker as Record<string, unknown>).size)
      : undefined,
    markerSymbol: series.marker && typeof series.marker === "object" && typeof (series.marker as Record<string, unknown>).symbol === "string"
      ? String((series.marker as Record<string, unknown>).symbol)
      : undefined,
    name: resolveSeriesName(workbook, workbookSheetIndex, series.name),
    negativeColor: undefined,
    negativeLineColor: undefined,
    raw: {
      ...series,
      chartCategoryReferenceValues: categories,
      chartCategoryNumericValues: resolveReferenceValues(workbook, workbookSheetIndex, categoriesRef, "value"),
      chartReferenceHiddenCells: Object.fromEntries([categoriesRef, valuesRef, bubbleSizeRef]
        .filter(reference => reference?.formula)
        .map(reference => [reference!.formula!, referenceHiddenCells(workbook, workbookSheetIndex, reference) ?? []])),
      unresolvedCategoriesReference: Boolean(categoriesRef?.formula && !resolveReferenceSheet(workbook, workbookSheetIndex, categoriesRef.formula).sheet),
      unresolvedValuesReference: Boolean(valuesRef?.formula && !resolveReferenceSheet(workbook, workbookSheetIndex, valuesRef.formula).sheet),
      unresolvedBubbleSizeReference: Boolean(bubbleSizeRef?.formula && !resolveReferenceSheet(workbook, workbookSheetIndex, bubbleSizeRef.formula).sheet),
      unresolvedNameReference: typeof series.name === "string" && series.name.includes("!")
        && !resolveReferenceSheet(workbook, workbookSheetIndex, series.name).sheet
    },
    shapeProperties,
    smooth: typeof series.smooth === "boolean" ? series.smooth : undefined,
    values: resolveReferenceValues(workbook, workbookSheetIndex, valuesRef, "value").map((value) => (
      typeof value === "number" && Number.isFinite(value) ? value : null
    )),
    valuesRef
  };
}

function normalizeChartTypeGroup(
  workbook: Workbook,
  workbookSheetIndex: number,
  chartId: string,
  raw: unknown,
  index: number
): XlsxChartTypeGroup | null {
  if (!raw || typeof raw !== "object") {
    return null;
  }

  const group = raw as Record<string, unknown>;
  const rawSeries = Array.isArray(group.series) ? group.series : [];
  return {
    axisIds: Array.isArray(group.axisIds)
      ? group.axisIds.filter((value): value is number => typeof value === "number" && Number.isFinite(value))
      : undefined,
    chartType: typeof group.chartType === "string" ? group.chartType : "ColumnClustered",
    dataLabels: normalizeChartDataLabels(group.dataLabels),
    gapWidth: typeof group.gapWidth === "number" && Number.isFinite(group.gapWidth) ? group.gapWidth : undefined,
    is3d: typeof group.is3D === "boolean" ? group.is3D : undefined,
    overlap: typeof group.overlap === "number" && Number.isFinite(group.overlap) ? group.overlap : undefined,
    raw: group,
    series: rawSeries.map((entry, seriesIndex) => (
      normalizeChartSeries(workbook, workbookSheetIndex, `${chartId}-group-${index}`, entry, seriesIndex)
    )),
    varyColors: typeof group.varyColors === "boolean" ? group.varyColors : undefined
  };
}

function normalizeChartsheet(raw: unknown, index: number): XlsxChartsheet {
  const chartsheet = raw && typeof raw === "object" ? raw as Record<string, unknown> : {};
  return {
    chartIds: Array.isArray(chartsheet.chartIds) ? chartsheet.chartIds.filter((value): value is string => typeof value === "string") : [],
    chartPath: typeof chartsheet.chartPath === "string" ? chartsheet.chartPath : undefined,
    id: `chartsheet-${index}`,
    index,
    name: typeof chartsheet.name === "string" ? chartsheet.name : `Chart ${index + 1}`,
    raw: chartsheet,
    workbookSheetIndex: typeof chartsheet.workbookSheetIndex === "number" ? chartsheet.workbookSheetIndex : undefined
  };
}

function buildTabs(
  workbook: Workbook,
  chartsheets: XlsxChartsheet[],
  visibleSheetIndexByWorkbookSheetIndex: Map<number, number>,
  showHiddenSheets = false
): XlsxWorkbookTab[] {
  const rawOrder = Array.isArray(workbook.sheetOrder) ? workbook.sheetOrder as Array<Record<string, unknown>> : [];
  if (rawOrder.length === 0) {
    return workbook.sheetNames.flatMap((name, index) => {
      const worksheet = workbook.getSheet(index);
      const visibility = normalizeWorksheetVisibility(worksheet.visibility);
      if (!showHiddenSheets && visibility !== "visible") {
        return [];
      }

      return [{
        id: `sheet-${index}`,
        index,
        kind: "sheet" as const,
        name,
        sheetIndex: visibleSheetIndexByWorkbookSheetIndex.get(index) ?? index,
        visibility,
        workbookSheetIndex: index
      }];
    });
  }

  return rawOrder.flatMap<XlsxWorkbookTab>((entry, index) => {
    const slotType = typeof entry.slotType === "string" ? entry.slotType : "worksheet";
    const slotIndex = typeof entry.index === "number" ? entry.index : index;
    if (slotType === "chartsheet") {
      const chartsheet = chartsheets[slotIndex];
      const visibility = normalizeWorksheetVisibility(chartsheet?.raw?.visibility);
      if (!showHiddenSheets && visibility !== "visible") return [];
      return chartsheet ? [{
        chartsheetIndex: slotIndex,
        id: `chartsheet-${slotIndex}`,
        index,
        kind: "chartsheet" as const,
        name: chartsheet.name,
        visibility
      }] : [];
    }

    const worksheet = workbook.getSheet(slotIndex);
    const visibility = normalizeWorksheetVisibility(worksheet.visibility);
    if (!showHiddenSheets && visibility !== "visible") {
      return [];
    }

    return [{
      id: `sheet-${slotIndex}`,
      index,
      kind: "sheet" as const,
      name: worksheet.name,
      sheetIndex: visibleSheetIndexByWorkbookSheetIndex.get(slotIndex) ?? slotIndex,
      visibility,
      workbookSheetIndex: slotIndex
    }];
  });
}

function collectChartOriginsForSheet(
  archive: Record<string, Uint8Array>,
  origin: WorkbookImageSheetOrigin | null
) {
  if (!origin) {
    return [] as WorkbookChartOrigin[];
  }

  const chartOrigins: WorkbookChartOrigin[] = [];

  for (const attachment of origin.attachments) {
    const drawingXml = readArchiveText(archive, attachment.drawingPath);
    const relsXml = readArchiveText(archive, attachment.drawingRelsPath);
    if (!drawingXml || !relsXml) {
      continue;
    }

    const drawingDocument = parseXml(drawingXml);
    const relsDocument = parseXml(relsXml);
    if (!drawingDocument || !relsDocument) {
      continue;
    }

    const relationships = new Map<string, { target: string; type: string | null }>();
    for (const node of getLocalDescendants(relsDocument, "Relationship")) {
      const id = node.getAttribute("Id");
      const target = node.getAttribute("Target");
      const type = node.getAttribute("Type");
      if (id && target) {
        relationships.set(id, {
          target: resolveRelationshipPath(attachment.drawingRelsPath ?? attachment.drawingPath, target),
          type
        });
      }
    }

    const anchorNodes = Array.from(drawingDocument.documentElement.childNodes).filter(
      (node): node is Element => (
        node.nodeType === Node.ELEMENT_NODE
        && (
          (node as Element).localName === "twoCellAnchor"
          || (node as Element).localName === "oneCellAnchor"
          || (node as Element).localName === "absoluteAnchor"
        )
      )
    );

    let chartAnchorIndex = 0;
    for (const anchorNode of anchorNodes) {
      const graphicFrame = getFirstLocalDescendant(anchorNode, "graphicFrame");
      const chartNode = graphicFrame ? getFirstLocalDescendant(graphicFrame, "chart") : null;
      const relationshipId = chartNode?.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id")
        ?? chartNode?.getAttribute("r:id")
        ?? chartNode?.getAttribute("id");
      if (!relationshipId) {
        continue;
      }
      const relationship = relationships.get(relationshipId);
      if (!relationship || (relationship.type !== CHART_REL_TYPE && relationship.type !== CHART_EX_REL_TYPE)) {
        continue;
      }

      chartOrigins.push({
        anchorIndex: chartAnchorIndex,
        anchor: parseChartAnchorNode(anchorNode),
        chartKind: relationship.type === CHART_EX_REL_TYPE ? "modern" : "classic",
        chartPath: relationship.target,
        drawingPath: attachment.drawingPath,
        workbookSheetIndex: origin.workbookSheetIndex
      });
      chartAnchorIndex += 1;
    }
  }

  return chartOrigins;
}

function applyChartOrigins(
  chartsByWorkbookSheetIndex: XlsxChart[][],
  chartOriginsById: Map<string, WorkbookChartOrigin>,
  archive: Record<string, Uint8Array>,
  sheetOrigins: Array<WorkbookImageSheetOrigin | null>
) {
  for (let workbookSheetIndex = 0; workbookSheetIndex < chartsByWorkbookSheetIndex.length; workbookSheetIndex += 1) {
    const charts = chartsByWorkbookSheetIndex[workbookSheetIndex] ?? [];
    const origins = collectChartOriginsForSheet(archive, sheetOrigins[workbookSheetIndex] ?? null);
    const originsByKind = {
      classic: origins.filter((origin) => origin.chartKind === "classic"),
      modern: origins.filter((origin) => origin.chartKind === "modern")
    };
    const chartIndexByKind = {
      classic: 0,
      modern: 0
    };

    charts.forEach((chart) => {
      const chartKind = chart.id.startsWith("chart-ex-") ? "modern" : "classic";
      const origin = originsByKind[chartKind][chartIndexByKind[chartKind]];
      chartIndexByKind[chartKind] += 1;
      if (!origin) {
        return;
      }
      if (origin.anchor && !chart.raw?.pivotModified) {
        chart.anchor = origin.anchor;
      }
      chart.chartPath = origin.chartPath ?? undefined;
      chartOriginsById.set(chart.id, origin);
    });
  }
}

export function refreshChartRenderSource(
  chart: XlsxChart,
  imageAssets: Pick<WorkbookImageAssets, "archive" | "themePalette">,
  workbook?: Workbook | null
) {
  const next = { ...chart, series: chart.series.map(series => ({ ...series })) };
  applyChartStyleFromXml(next, next.chartPath, imageAssets.archive, imageAssets.themePalette,
    createArchiveChartReferenceResolver(imageAssets.archive), workbook ?? undefined);
  return next;
}

export function reusableChartsAfterValueEdit(
  assets: WorkbookChartAssets,
  images: WorkbookImageAssets,
  sheet: { name: string; workbookSheetIndex: number },
  cell: XlsxCellAddress
) {
  const reusable = new Map<string, XlsxChart>();
  if (images.dirtyArchivePaths.size) return reusable;
  for (const charts of assets.chartsByWorkbookSheetIndex) {
    for (const chart of charts) {
      if (!chart.chartPath || chart.raw?.pivotSource) continue;
      const bytes = images.archive[normalizeArchivePath(chart.chartPath)];
      if (!bytes || chartMayReadCell(bytes, chart.workbookSheetIndex, sheet, cell)) continue;
      reusable.set(chart.chartPath, chart);
    }
  }
  return reusable;
}

export function hydrateWorkbookChartStyles(
  chartsByWorkbookSheetIndex: XlsxChart[][],
  imageAssets: Pick<WorkbookImageAssets, "archive" | "sheetOrigins" | "themePalette">,
  chartsheets: XlsxChartsheet[] = [],
  workbook?: Workbook,
  reusable?: ReadonlyMap<string, XlsxChart>
) {
  const resolveReference = createArchiveChartReferenceResolver(imageAssets.archive);
  const chartOriginsById = new Map<string, WorkbookChartOrigin>();
  applyChartOrigins(chartsByWorkbookSheetIndex, chartOriginsById, imageAssets.archive, imageAssets.sheetOrigins);
  const chartsheetOrigins = collectChartsheetDrawingOrigins(imageAssets.archive, chartsheets);
  for (const chartsheet of chartsheets) {
    if (chartsheet.workbookSheetIndex == null) continue;
    const charts = chartsByWorkbookSheetIndex[chartsheet.workbookSheetIndex] ?? [];
    const origins = collectChartOriginsForSheet(imageAssets.archive, chartsheetOrigins.get(chartsheet.index) ?? null);
    for (const chart of charts) {
      const kind = chart.id.startsWith("chart-ex-") ? "modern" : "classic";
      const origin = origins.find((entry) => entry.chartKind === kind);
      if (!origin) continue;
      if (origin.anchor) chart.anchor = origin.anchor;
      chart.chartPath = origin.chartPath ?? undefined;
      chartsheet.chartPath = chart.chartPath;
      chartOriginsById.set(chart.id, origin);
    }
  }
  for (const charts of chartsByWorkbookSheetIndex) {
    for (const [index, chart] of charts.entries()) {
      const prior = chart.chartPath && reusable?.get(chart.chartPath);
      if (prior && prior.id === chart.id && prior.workbookSheetIndex === chart.workbookSheetIndex) {
        charts[index] = prior;
        continue;
      }
      applyChartStyleFromXml(chart, chart.chartPath, imageAssets.archive, imageAssets.themePalette, resolveReference, workbook);
      applyBuiltinChartDefaults(chart, imageAssets.themePalette);
    }
  }
  return chartOriginsById;
}

function normalizeClassicChartDrawing(
  workbook: Workbook,
  workbookSheetIndex: number,
  visibleSheetIndex: number,
  rawChart: unknown,
  chartIndex: number,
  chartId = `chart-${workbookSheetIndex}-${chartIndex}`
): XlsxChart {
  const drawing = rawChart && typeof rawChart === "object" ? rawChart as Record<string, unknown> : {};
  const chart = drawing.chart && typeof drawing.chart === "object"
    ? drawing.chart as Record<string, unknown>
    : {};
  const rawView3d = chart.view3D && typeof chart.view3D === "object"
    ? chart.view3D as Record<string, unknown>
    : null;
  const rawSeries = Array.isArray(chart.series) ? chart.series : [];
  const typeGroups = Array.isArray(chart.typeGroups)
    ? chart.typeGroups
      .map((entry, groupIndex) => normalizeChartTypeGroup(workbook, workbookSheetIndex, chartId, entry, groupIndex))
      .filter((value): value is XlsxChartTypeGroup => value != null)
    : [];
  let seriesOrdinal = 0;
  const series = typeGroups.some((group) => group.series.length > 0)
    ? typeGroups.flatMap((group) => {
        group.series = group.series.map((entry) => ({ ...entry, id: `${chartId}-series-${seriesOrdinal++}` }));
        return group.series;
      })
    : rawSeries.map((entry, seriesIndex) => normalizeChartSeries(workbook, workbookSheetIndex, chartId, entry, seriesIndex));
  const chartLevelDataLabels = normalizeChartDataLabels(chart.dataLabels);
  const firstSeriesDataLabels = rawSeries.length > 0 && rawSeries[0] && typeof rawSeries[0] === "object"
    ? normalizeChartDataLabels((rawSeries[0] as Record<string, unknown>).dataLabels)
    : null;
  return {
    anchor: normalizeChartAnchor(drawing.anchor),
    autoTitleDeleted: typeof chart.autoTitleDeleted === "boolean" ? chart.autoTitleDeleted : undefined,
    axes: Array.isArray(chart.axes) ? chart.axes.map(normalizeChartAxis).filter((value): value is XlsxChartAxis => Boolean(value)) : [],
    axisLabelColor: undefined,
    axisLineColor: undefined,
    categoryAxis: normalizeChartAxis(chart.categoryAxis),
    chartAreaBorderColor: undefined,
    chartAreaFillColor: undefined,
    chartColorPalette: undefined,
    chartColorPaletteOffset: undefined,
    chartPath: undefined,
    chartStyleId: undefined,
    chartType: typeof chart.chartType === "string" ? chart.chartType : "ColumnClustered",
    dataLabels: chartLevelDataLabels ?? firstSeriesDataLabels,
    displayBlanksAs: typeof chart.displayBlanksAs === "string" ? chart.displayBlanksAs : undefined,
    editable: true,
    firstSliceAngle: typeof chart.firstSliceAngle === "number" ? chart.firstSliceAngle : undefined,
    fontFamily: undefined,
    gapWidth: typeof chart.gapWidth === "number" ? chart.gapWidth : undefined,
    holeSize: typeof chart.holeSize === "number" ? chart.holeSize : undefined,
    id: chartId,
    is3d: typeof chart.is3D === "boolean" ? chart.is3D : typeof chart.is3d === "boolean" ? chart.is3d : undefined,
    legend: normalizeLegend(chart.legend)
      ? {
          ...normalizeLegend(chart.legend),
          position: normalizeLegendPosition(normalizeLegend(chart.legend)?.position)
        }
      : null,
    name: typeof drawing.name === "string" ? drawing.name : undefined,
    overlap: typeof chart.overlap === "number" ? chart.overlap : undefined,
    plotVisibleOnly: typeof chart.plotVisibleOnly === "boolean" ? chart.plotVisibleOnly : undefined,
    raw: chart,
    radarStyle: typeof chart.radarStyle === "string" ? chart.radarStyle : undefined,
    scatterStyle: typeof chart.scatterStyle === "string" ? chart.scatterStyle : undefined,
    roundedCorners: typeof chart.roundedCorners === "boolean" ? chart.roundedCorners : undefined,
    shape3d: typeof chart.shape === "string"
      ? chart.shape
      : typeof chart.shape3d === "string"
        ? chart.shape3d
        : undefined,
    seriesAxis: null,
    series,
    sheetIndex: visibleSheetIndex,
    showDlblsOverMax: typeof chart.showDlblsOverMax === "boolean" ? chart.showDlblsOverMax : undefined,
    sideWall: null,
    backWall: null,
    bubbleScale: typeof chart.bubbleScale === "number" ? chart.bubbleScale : undefined,
    bubble3d: typeof chart.bubble3d === "boolean" ? chart.bubble3d : undefined,
    floor: null,
    surfaceMaterial: undefined,
    textColor: undefined,
    title: typeof chart.title === "string" ? chart.title : undefined,
    titleColor: undefined,
    titleFontFamily: undefined,
    typeGroups,
    valueAxis: normalizeChartAxis(chart.valueAxis),
    varyColors: typeof chart.varyColors === "boolean" ? chart.varyColors : undefined,
    view3d: rawView3d
      ? {
          depthPercent: typeof rawView3d.depthPercent === "number" ? rawView3d.depthPercent : undefined,
          heightPercent: typeof rawView3d.heightPercent === "number" ? rawView3d.heightPercent : undefined,
          perspective: typeof rawView3d.perspective === "number" ? rawView3d.perspective : undefined,
          rAngAx: typeof rawView3d.rAngAx === "boolean"
            ? rawView3d.rAngAx
            : typeof rawView3d.rightAngleAxes === "boolean"
              ? rawView3d.rightAngleAxes
              : undefined,
          rotX: typeof rawView3d.rotX === "number"
            ? rawView3d.rotX
            : typeof rawView3d.rotateX === "number"
              ? rawView3d.rotateX
              : undefined,
          rotY: typeof rawView3d.rotY === "number"
            ? rawView3d.rotY
            : typeof rawView3d.rotateY === "number"
              ? rawView3d.rotateY
              : undefined
        }
      : undefined,
    wireframe: typeof chart.wireframe === "boolean" ? chart.wireframe : undefined,
    workbookSheetIndex,
    zIndex: Array.isArray(drawing.drawingPath) && typeof drawing.drawingPath[0] === "number"
      ? drawing.drawingPath[0] + 1
      : chartIndex + 1
  } satisfies XlsxChart;
}

export function loadWorkbookChartAssets(
  workbook: Workbook,
  imageAssets: Pick<WorkbookImageAssets, "archive" | "sheetOrigins" | "themePalette"> | null,
  visibleSheetIndexByWorkbookSheetIndex: Map<number, number>,
  showHiddenSheets = false,
  reusable?: ReadonlyMap<string, XlsxChart>
): WorkbookChartAssets {
  const excludedChartIds = new Set<string>();
  const chartsByWorkbookSheetIndex = Array.from({ length: workbook.sheetCount }, (_, workbookSheetIndex) => {
    const worksheet = workbook.getSheet(workbookSheetIndex);
    const rawCharts = worksheet.charts;
    const rawChartsEx = worksheet.chartsEx;
    const visibleSheetIndex = visibleSheetIndexByWorkbookSheetIndex.get(workbookSheetIndex) ?? workbookSheetIndex;

    const classicCharts = rawCharts.map((rawChart, chartIndex) => {
      const chartId = `chart-${workbookSheetIndex}-${chartIndex}`;
      if (rawChart.hidden || !rawChart.anchor) {
        excludedChartIds.add(chartId);
      }
      return normalizeClassicChartDrawing(workbook, workbookSheetIndex, visibleSheetIndex, rawChart, chartIndex, chartId);
    });

    const modernCharts = rawChartsEx.map((rawChartEx, chartExIndex) => {
      const chartId = `chart-ex-${workbookSheetIndex}-${chartExIndex}`;
      if (rawChartEx.hidden || !rawChartEx.anchor) {
        excludedChartIds.add(chartId);
      }
      return normalizeChartExChart(
        workbook,
        workbookSheetIndex,
        visibleSheetIndex,
        rawChartEx,
        chartExIndex,
        imageAssets?.themePalette ?? null
      );
    });

    return [...classicCharts, ...modernCharts];
  });

  const chartsheets = Array.isArray(workbook.chartsheets)
    ? workbook.chartsheets.map((entry, index) => normalizeChartsheet(entry, index))
    : [];
  for (const chartsheet of chartsheets) {
    const workbookSheetIndex = workbook.sheetCount + chartsheet.index;
    const raw = chartsheet.raw;
    const charts: XlsxChart[] = [];
    if (raw?.chart && typeof raw.chart === "object") {
      charts.push(normalizeClassicChartDrawing(
        workbook, workbookSheetIndex, workbookSheetIndex, raw, 0, `${chartsheet.id}-chart-0`
      ));
    }
    if (raw?.chartEx && typeof raw.chartEx === "object") {
      charts.push(normalizeChartExChart(
        workbook, workbookSheetIndex, workbookSheetIndex, raw, 0, imageAssets?.themePalette ?? null
      ));
    }
    chartsByWorkbookSheetIndex[workbookSheetIndex] = charts;
    chartsheet.chartIds = charts.map((chart) => chart.id);
    chartsheet.workbookSheetIndex = workbookSheetIndex;
  }
  const tabs = buildTabs(workbook, chartsheets, visibleSheetIndexByWorkbookSheetIndex, showHiddenSheets);
  const chartOriginsById = imageAssets
    ? hydrateWorkbookChartStyles(chartsByWorkbookSheetIndex, imageAssets, chartsheets, workbook, reusable)
    : new Map<string, WorkbookChartOrigin>();

  if (imageAssets) {
    for (let index = 0; index < chartsByWorkbookSheetIndex.length; index += 1) {
      chartsByWorkbookSheetIndex[index] = (chartsByWorkbookSheetIndex[index] ?? [])
        .filter((chart) => !excludedChartIds.has(chart.id));
    }
    for (const id of excludedChartIds) {
      chartOriginsById.delete(id);
    }
  } else {
    for (let index = 0; index < chartsByWorkbookSheetIndex.length; index += 1) {
      chartsByWorkbookSheetIndex[index] = (chartsByWorkbookSheetIndex[index] ?? [])
        .filter((chart) => !excludedChartIds.has(chart.id));
    }
    for (const charts of chartsByWorkbookSheetIndex) {
      for (const chart of charts) {
        applyBuiltinChartDefaults(chart, null);
      }
    }
  }

  return {
    chartOriginsById,
    chartsByWorkbookSheetIndex,
    chartsheets,
    tabs
  };
}

function getChartAnchorNodes(drawingDocument: XMLDocument) {
  return Array.from(drawingDocument.documentElement.childNodes).filter(
    (node): node is Element => (
      node.nodeType === Node.ELEMENT_NODE
      && (
        (node as Element).localName === "twoCellAnchor"
        || (node as Element).localName === "oneCellAnchor"
        || (node as Element).localName === "absoluteAnchor"
      )
    )
  )
    .filter((anchorNode) => {
      const graphicFrame = getFirstLocalChild(anchorNode, "graphicFrame");
      return Boolean(graphicFrame && getFirstLocalDescendant(graphicFrame, "chart"));
    });
}

function updateMarkerNode(markerNode: Element | null, marker: { col: number; colOffsetEmu: number; row: number; rowOffsetEmu: number }) {
  if (!markerNode) {
    return;
  }

  setLeafValue(markerNode, "col", String(Math.max(0, Math.round(marker.col))));
  setLeafValue(markerNode, "colOff", String(Math.max(0, Math.round(marker.colOffsetEmu))));
  setLeafValue(markerNode, "row", String(Math.max(0, Math.round(marker.row))));
  setLeafValue(markerNode, "rowOff", String(Math.max(0, Math.round(marker.rowOffsetEmu))));
}

function updateAnchorNode(anchorNode: Element, anchor: XlsxImageAnchor) {
  if (anchor.kind === "two-cell") {
    updateMarkerNode(getFirstLocalChild(anchorNode, "from"), anchor.from);
    updateMarkerNode(getFirstLocalChild(anchorNode, "to"), anchor.to);
    return;
  }

  if (anchor.kind === "one-cell") {
    updateMarkerNode(getFirstLocalChild(anchorNode, "from"), anchor.from);
    const ext = getFirstLocalChild(anchorNode, "ext");
    if (ext) {
      ext.setAttribute("cx", String(Math.max(0, Math.round(anchor.sizeEmu.cx))));
      ext.setAttribute("cy", String(Math.max(0, Math.round(anchor.sizeEmu.cy))));
    }
    return;
  }

  const pos = getFirstLocalChild(anchorNode, "pos");
  if (pos) {
    pos.setAttribute("x", String(Math.max(0, Math.round(anchor.positionEmu.x))));
    pos.setAttribute("y", String(Math.max(0, Math.round(anchor.positionEmu.y))));
  }
  const ext = getFirstLocalChild(anchorNode, "ext");
  if (ext) {
    ext.setAttribute("cx", String(Math.max(0, Math.round(anchor.sizeEmu.cx))));
    ext.setAttribute("cy", String(Math.max(0, Math.round(anchor.sizeEmu.cy))));
  }
}

function setChartTitle(chartNode: Element, value: string | undefined) {
  const existing = getFirstLocalChild(chartNode, "title");
  if (!value) {
    existing?.remove();
    return;
  }

  const titleNode = existing ?? chartNode.insertBefore(
    chartNode.ownerDocument.createElementNS(CHART_NS, "c:title"),
    chartNode.firstChild
  );
  while (titleNode.firstChild) {
    titleNode.removeChild(titleNode.firstChild);
  }
  const tx = titleNode.ownerDocument.createElementNS(CHART_NS, "c:tx");
  const rich = titleNode.ownerDocument.createElementNS(CHART_NS, "c:rich");
  const bodyPr = titleNode.ownerDocument.createElementNS(DRAWINGML_NS, "a:bodyPr");
  const lstStyle = titleNode.ownerDocument.createElementNS(DRAWINGML_NS, "a:lstStyle");
  const p = titleNode.ownerDocument.createElementNS(DRAWINGML_NS, "a:p");
  const r = titleNode.ownerDocument.createElementNS(DRAWINGML_NS, "a:r");
  const t = titleNode.ownerDocument.createElementNS(DRAWINGML_NS, "a:t");
  t.textContent = value;
  r.appendChild(t);
  p.appendChild(r);
  rich.append(bodyPr, lstStyle, p);
  tx.appendChild(rich);
  titleNode.appendChild(tx);
}

function setRefFormula(parent: Element, refNodeName: string, formula: string | undefined) {
  for (const name of ["multiLvlStrRef", "strRef", "numRef", "strLit", "numLit"]) {
    if (name !== refNodeName) removeLocalChildren(parent, name);
  }
  if (!formula) {
    removeLocalChildren(parent, refNodeName);
    return;
  }

  const refNode = ensureChild(parent, refNodeName);
  setLeafValue(refNode, "f", formula);
}

function setSeriesText(seriesNode: Element, series: XlsxChartSeries) {
  const raw = series.raw && typeof series.raw === "object" ? series.raw as Record<string, unknown> : null;
  const nameFormula = typeof raw?.name === "string" && raw.name.length > 0 ? raw.name : undefined;
  if (!nameFormula && series.name === undefined) {
    return;
  }

  const tx = ensureChild(seriesNode, "tx");
  removeLocalChildren(tx, "strRef");
  removeLocalChildren(tx, "v");
  if (nameFormula) {
    const strRef = ensureChild(tx, "strRef");
    setLeafValue(strRef, "f", nameFormula);
    return;
  }

  setLeafValue(tx, "v", series.name ?? "");
}

function updateSeriesNodes(plotAreaNode: Element, chart: Partial<XlsxChart>) {
  if (!chart.series) {
    return;
  }

  const seriesNodes = getLocalDescendants(plotAreaNode, "ser");
  chart.series.forEach((series, index) => {
    const seriesNode = seriesNodes[index];
    if (!seriesNode) {
      return;
    }

    setSeriesText(seriesNode, series);
    if (series.categoriesRef?.formula) {
      const target = getFirstLocalChild(seriesNode, "xVal")
        ?? getFirstLocalChild(seriesNode, "cat")
        ?? (
          chart.chartType === "Scatter" || chart.chartType === "ScatterLines" || chart.chartType === "ScatterSmooth" || chart.chartType === "Bubble"
            ? ensureChild(seriesNode, "xVal")
            : ensureChild(seriesNode, "cat")
        );
      const hierarchy = series.raw?.chartHierarchyCategories as Array<Array<{ level: number; label: string }>> | undefined;
      const categoryRefName = target.localName === "xVal" || getFirstLocalChild(target, "numRef") ? "numRef"
        : hierarchy ? "multiLvlStrRef" : "strRef";
      setRefFormula(target, categoryRefName, series.categoriesRef.formula);
      if (categoryRefName === "multiLvlStrRef" && hierarchy) {
        const reference = ensureChild(target, categoryRefName);
        removeLocalChildren(reference, "multiLvlStrCache");
        const cache = ensureChild(reference, "multiLvlStrCache");
        ensureChild(cache, "ptCount").setAttribute("val", String(hierarchy.length));
        const levelCount = hierarchy.reduce((count, point) => Math.max(count, ...point.map(entry => entry.level + 1)), 0);
        for (let level = 0; level < levelCount; level += 1) {
          const levelNode = cache.ownerDocument.createElementNS(CHART_NS, "c:lvl");
          hierarchy.forEach((point, index) => {
            const entry = point.find(item => item.level === level);
            if (!entry) return;
            const pointNode = cache.ownerDocument.createElementNS(CHART_NS, "c:pt");
            pointNode.setAttribute("idx", String(index));
            setLeafValue(pointNode, "v", entry.label);
            levelNode.appendChild(pointNode);
          });
          cache.appendChild(levelNode);
        }
      }
    }
    if (series.valuesRef?.formula) {
      const target = getFirstLocalChild(seriesNode, "yVal")
        ?? getFirstLocalChild(seriesNode, "val")
        ?? (
          chart.chartType === "Scatter" || chart.chartType === "ScatterLines" || chart.chartType === "ScatterSmooth" || chart.chartType === "Bubble"
            ? ensureChild(seriesNode, "yVal")
            : ensureChild(seriesNode, "val")
        );
      setRefFormula(target, "numRef", series.valuesRef.formula);
    }
    if (series.bubbleSizeRef) {
      const target = getFirstLocalChild(seriesNode, "bubbleSize") ?? ensureChild(seriesNode, "bubbleSize");
      setRefFormula(target, "numRef", series.bubbleSizeRef.formula);
    }
    if (series.invertIfNegative !== undefined) {
      setBooleanValue(seriesNode, "invertIfNegative", series.invertIfNegative);
    }
    if (series.smooth !== undefined) {
      setBooleanValue(seriesNode, "smooth", series.smooth);
    }
  });
}

function updateAxisNode(axisNode: Element | null, axis: XlsxChartAxis | null | undefined) {
  if (!axisNode || !axis) {
    return;
  }

  if (axis.position) {
    setLeafValue(ensureChild(axisNode, "axPos"), "val", axis.position);
    getFirstLocalChild(axisNode, "axPos")?.setAttribute("val", axis.position);
  }
  if (axis.majorGridlines !== undefined) {
    const gridlines = getFirstLocalChild(axisNode, "majorGridlines");
    if (axis.majorGridlines && !gridlines) {
      axisNode.appendChild(axisNode.ownerDocument.createElementNS(CHART_NS, "c:majorGridlines"));
    } else if (!axis.majorGridlines) {
      gridlines?.remove();
    }
  }
  if (axis.minorGridlines !== undefined) {
    const gridlines = getFirstLocalChild(axisNode, "minorGridlines");
    if (axis.minorGridlines && !gridlines) {
      axisNode.appendChild(axisNode.ownerDocument.createElementNS(CHART_NS, "c:minorGridlines"));
    } else if (!axis.minorGridlines) {
      gridlines?.remove();
    }
  }
  if (axis.majorTickMark) {
    getFirstLocalChild(axisNode, "majorTickMark")?.setAttribute("val", axis.majorTickMark)
      ?? setBooleanValue(axisNode, "majorTickMark", false).setAttribute("val", axis.majorTickMark);
  }
  if (axis.minorTickMark) {
    getFirstLocalChild(axisNode, "minorTickMark")?.setAttribute("val", axis.minorTickMark)
      ?? setBooleanValue(axisNode, "minorTickMark", false).setAttribute("val", axis.minorTickMark);
  }
  if (axis.labelPosition) {
    getFirstLocalChild(axisNode, "tickLblPos")?.setAttribute("val", axis.labelPosition)
      ?? setBooleanValue(axisNode, "tickLblPos", false).setAttribute("val", axis.labelPosition);
  }
  if (axis.crosses) {
    getFirstLocalChild(axisNode, "crosses")?.setAttribute("val", axis.crosses)
      ?? setBooleanValue(axisNode, "crosses", false).setAttribute("val", axis.crosses);
  }
  if (axis.crossBetween) {
    getFirstLocalChild(axisNode, "crossBetween")?.setAttribute("val", axis.crossBetween)
      ?? setBooleanValue(axisNode, "crossBetween", false).setAttribute("val", axis.crossBetween);
  }
  if (axis.delete !== undefined) {
    setBooleanValue(axisNode, "delete", axis.delete);
  }
  if (axis.numberFormat?.formatCode) {
    const numFmt = ensureChild(axisNode, "numFmt");
    numFmt.setAttribute("formatCode", axis.numberFormat.formatCode);
    if (axis.numberFormat.sourceLinked !== undefined) {
      numFmt.setAttribute("sourceLinked", axis.numberFormat.sourceLinked ? "1" : "0");
    }
  }
}

function updateDataLabels(chartTypeNode: Element, labels: XlsxChartDataLabels | null | undefined) {
  if (!labels) {
    return;
  }

  const labelsNode = ensureChild(chartTypeNode, "dLbls");
  if (labels.showLegendKey !== undefined) {
    setBooleanValue(labelsNode, "showLegendKey", labels.showLegendKey);
  }
  if (labels.showValue !== undefined) {
    setBooleanValue(labelsNode, "showVal", labels.showValue);
  }
  if (labels.showCategoryName !== undefined) {
    setBooleanValue(labelsNode, "showCatName", labels.showCategoryName);
  }
  if (labels.showSeriesName !== undefined) {
    setBooleanValue(labelsNode, "showSerName", labels.showSeriesName);
  }
  if (labels.showPercent !== undefined) {
    setBooleanValue(labelsNode, "showPercent", labels.showPercent);
  }
  if (labels.showBubbleSize !== undefined) {
    setBooleanValue(labelsNode, "showBubbleSize", labels.showBubbleSize);
  }
}

export function updateWorkbookChartAnchor(
  imageAssets: Pick<WorkbookImageAssets, "archive" | "dirtyArchivePaths">,
  chartAssets: WorkbookChartAssets,
  chartId: string,
  anchor: XlsxImageAnchor
) {
  const origin = chartAssets.chartOriginsById.get(chartId);
  if (!origin) {
    return false;
  }

  const drawingXml = readArchiveText(imageAssets.archive, origin.drawingPath);
  if (!drawingXml) {
    return false;
  }

  const drawingDocument = parseXml(drawingXml);
  if (!drawingDocument) {
    return false;
  }

  const anchorNode = getChartAnchorNodes(drawingDocument)[origin.anchorIndex];
  if (!anchorNode) {
    return false;
  }

  updateAnchorNode(anchorNode, anchor);
  imageAssets.archive[normalizeArchivePath(origin.drawingPath)] = strToU8(serializeXml(drawingDocument));
  imageAssets.dirtyArchivePaths.add(normalizeArchivePath(origin.drawingPath));
  return true;
}

export function updateWorkbookChartDefinition(
  imageAssets: Pick<WorkbookImageAssets, "archive" | "dirtyArchivePaths">,
  chartAssets: WorkbookChartAssets,
  chartId: string,
  patch: Partial<XlsxChart>
) {
  const origin = chartAssets.chartOriginsById.get(chartId);
  if (!origin?.chartPath) {
    return false;
  }

  const chartXml = readArchiveText(imageAssets.archive, origin.chartPath);
  if (!chartXml) {
    return false;
  }

  const chartDocument = parseXml(chartXml);
  if (!chartDocument) {
    return false;
  }

  const chartNode = getFirstLocalDescendant(chartDocument, "chart");
  const plotAreaNode = chartNode ? getFirstLocalChild(chartNode, "plotArea") : null;
  const chartTypeNode = findPrimaryChartTypeNode(plotAreaNode);
  if (!chartNode || !plotAreaNode || !chartTypeNode) {
    return false;
  }

  if (patch.title !== undefined) {
    setChartTitle(chartNode, patch.title);
  }
  if (patch.displayBlanksAs) {
    const node = ensureChild(chartNode, "dispBlanksAs");
    node.setAttribute("val", patch.displayBlanksAs);
  }
  if (patch.roundedCorners !== undefined) {
    setBooleanValue(chartNode, "roundedCorners", patch.roundedCorners);
  }
  if (patch.showDlblsOverMax !== undefined) {
    setBooleanValue(chartNode, "showDLblsOverMax", patch.showDlblsOverMax);
  }
  if (patch.varyColors !== undefined) {
    setBooleanValue(chartTypeNode, "varyColors", patch.varyColors);
  }
  if (patch.gapWidth !== undefined) {
    setNumericValue(chartTypeNode, "gapWidth", patch.gapWidth);
  }
  if (patch.overlap !== undefined) {
    const overlapNode = ensureChild(chartTypeNode, "overlap");
    overlapNode.setAttribute("val", String(Math.round(patch.overlap)));
  }
  if (patch.dataLabels) {
    updateDataLabels(chartTypeNode, patch.dataLabels);
  }
  updateSeriesNodes(plotAreaNode, patch);
  updateAxisNode(
    getLocalChildren(plotAreaNode, "catAx")[0]
      ?? getLocalChildren(plotAreaNode, "dateAx")[0]
      ?? getLocalChildren(plotAreaNode, "serAx")[0]
      ?? null,
    patch.categoryAxis
  );
  updateAxisNode(getLocalChildren(plotAreaNode, "valAx")[0] ?? null, patch.valueAxis);

  imageAssets.archive[normalizeArchivePath(origin.chartPath)] = strToU8(serializeXml(chartDocument));
  imageAssets.dirtyArchivePaths.add(normalizeArchivePath(origin.chartPath));
  return true;
}
