import type { XlsxCellEdit } from "../types";
import { parseXlsxRange, cellAddressToA1 } from "../range-reference.ts";
import type { JsonSchema } from "./tool.ts";

const text = { type: "string" } as const;
const number = { type: "number" } as const;
const flag = { type: "boolean" } as const;
const list = { type: "array", items: text } as const;
const choice = <const T extends string[]>(...values: T) => ({ type: "string" as const, enum: values });
const sheet = { ...text, description: "Exact worksheet name." };
const range = { ...text, description: "Unqualified rectangular A1 address." };
const destination = { ...text, description: "Top left destination cell." };
const name = { ...text, description: "Object name." };
const comparison = choice(
  "equal",
  "notEqual",
  "greaterThan",
  "greaterThanOrEqual",
  "lessThan",
  "lessThanOrEqual",
  "between",
  "notBetween"
);
function spec<const P extends Record<string, JsonSchema>, const K extends (keyof P & string)[]>(
  description: string,
  properties: P,
  ...required: K
) {
  return { description, properties, required };
}
export const commands = {
  xlsx_range: spec(
    "Copy or move a rectangle to destination, autofill by repeating the source across a target range with relative formulas, clear contents, or transform text in place.",
    {
      sheet,
      range,
      action: choice("copy", "move", "autofill", "clear", "trim", "uppercase", "lowercase", "replace"),
      destination,
      target: range,
      targetSheet: text,
      find: text,
      replacement: text,
    },
    "sheet",
    "range",
    "action"
  ),
  xlsx_format: spec(
    "Use action style to format cells. Colors use six RGB digits. Set fill to 'none' to clear the cell background. Use conditional with operator, value and fill for a cell comparison rule, or clearConditional to remove matching rules.",
    {
      sheet,
      range,
      action: choice("style", "conditional", "clearConditional"),
      font: text,
      size: number,
      bold: flag,
      italic: flag,
      underline: flag,
      color: text,
      fill: text,
      border: choice("thin", "medium", "thick", "dashed", "dotted", "double", "none"),
      borderColor: text,
      align: choice("left", "center", "right", "justify", "general"),
      vertical: choice("top", "center", "bottom"),
      wrap: flag,
      numberFormat: text,
      operator: comparison,
      value: text,
      value2: text,
    },
    "sheet",
    "range",
    "action"
  ),
  xlsx_structure: spec(
    "Use range to identify rows or columns to insert before, delete or resize. Size in points for rows or character widths for columns. Freeze above and left of range.",
    {
      sheet,
      range,
      action: choice(
        "insertRows",
        "deleteRows",
        "insertColumns",
        "deleteColumns",
        "rowHeight",
        "columnWidth",
        "merge",
        "unmerge",
        "freeze",
        "unfreeze"
      ),
      size: number,
    },
    "sheet",
    "range",
    "action"
  ),
  xlsx_sheet: spec(
    "Create a worksheet named sheet, rename sheet to newName, or delete sheet.",
    { sheet, action: choice("create", "rename", "delete"), newName: text },
    "sheet",
    "action"
  ),
  xlsx_table: spec(
    "Create a named Excel table with headers from a range. Sort or filter an existing named table by column header. Supply values for a filter. Remove keeps cell data.",
    {
      sheet,
      name,
      action: choice("create", "sort", "filter", "clearFilter", "remove"),
      range,
      column: text,
      order: choice("ascending", "descending"),
      values: list,
      style: text,
    },
    "sheet",
    "name",
    "action"
  ),
  xlsx_chart: spec(
    "Create a named chart from a range with headers and categories in the first column. Supply destination and chartType. Update its title, position, type or source by name, or remove it.",
    {
      sheet,
      name,
      action: choice("create", "update", "remove"),
      range,
      sourceSheet: text,
      destination,
      chartType: choice("column", "bar", "line", "pie", "area", "doughnut"),
      title: text,
    },
    "sheet",
    "name",
    "action"
  ),
  xlsx_pivot: spec(
    "Create a pivot on sheet at destination with sourceSheet, range, rows and optional columns (distinct source header names, omit unused axes), valueField and aggregation. Update, refresh or remove by name.",
    {
      sheet,
      name,
      action: choice("create", "update", "refresh", "remove"),
      sourceSheet: text,
      range,
      destination,
      rows: { ...list, description: "Array of exact row field names from the source headers." },
      columns: {
        ...list,
        description: "Array of distinct column field names. Use an empty array for no column grouping.",
      },
      valueField: text,
      aggregation: choice("sum", "count", "average", "min", "max", "product"),
      layout: choice("compact", "outline", "tabular"),
    },
    "sheet",
    "name",
    "action"
  ),
  xlsx_validate: spec(
    "Set a dropdown with values or a source formula, numeric/date/text-length validation with operator and formula, a custom formula, or clear a matching rule.",
    {
      sheet,
      range,
      action: choice("list", "whole", "decimal", "date", "textLength", "custom", "clear"),
      values: list,
      formula: text,
      formula2: text,
      operator: comparison,
      allowBlank: flag,
    },
    "sheet",
    "range",
    "action"
  ),
};
export type Value<S> = S extends { enum: infer T extends string[] }
  ? T[number]
  : S extends { type: "boolean" }
  ? boolean
  : S extends { type: "number" }
  ? number
  : S extends { type: "array" }
  ? readonly string[]
  : string;
type Args<T extends (typeof commands)[keyof typeof commands]> = {
  [K in T["required"][number] & keyof T["properties"]]: Value<T["properties"][K]>;
} & { [K in Exclude<keyof T["properties"], T["required"][number]>]?: Value<T["properties"][K]> };
export type XlsxWorkbookCommand = {
  [K in keyof typeof commands]: { kind: K } & Args<(typeof commands)[K]>;
}[keyof typeof commands];
export type XlsxAgentOperation = (XlsxCellEdit & { sheet?: string }) | XlsxWorkbookCommand;

export function rect(ref: string | undefined, limit = 100000) {
  const parsed = ref && parseXlsxRange(ref);
  if (!parsed || parsed.sheetName || parsed.kind !== "cells")
    throw new Error("Supply an A1 cell or rectangular range.");
  const { start, end } = parsed.range;
  if ((end.row - start.row + 1) * (end.col - start.col + 1) > limit)
    throw new Error("Range exceeds the operation limit.");
  return parsed.range;
}
export function address(ref?: string) {
  const { start, end } = rect(ref);
  if (start.row !== end.row || start.col !== end.col) throw new Error("Supply a single target cell.");
  return start;
}
export function a1(ref: string) {
  const { start, end } = rect(ref);
  return cellAddressToA1(start) + ":" + cellAddressToA1(end);
}
export function parseCommand(
  kind: keyof typeof commands,
  input: Record<string, unknown>
): XlsxWorkbookCommand {
  const spec = Object.hasOwn(commands, kind) && commands[kind];
  if (!spec) throw new Error("Unknown workbook command.");
  const entries: Record<string, unknown> = { kind };
  for (const field of spec.required) if (!Object.hasOwn(input, field)) throw new Error("Missing " + field);
  for (const [field, value] of Object.entries(input)) {
    const schema: JsonSchema = (spec.properties as Record<string, JsonSchema>)[field];
    if (
      !Object.hasOwn(spec.properties, field) ||
      !(schema.type === "array"
        ? Array.isArray(value) &&
          value.length <= 256 &&
          value.every((v) => typeof v === "string" && v.length <= 255 && !/[\x00-\x1f]/.test(v))
        : typeof value === schema.type) ||
      (schema.enum && !schema.enum.includes(value)) ||
      (typeof value === "number" && !Number.isFinite(value)) ||
      (typeof value === "string" &&
        (value.length > 1024 ||
          /[\x00-\x1f]/.test(value) ||
          (!value.trim() && field !== "replacement" && field !== "title")))
    )
      throw new Error("Invalid " + field + (schema?.enum ? ". Choose " + schema.enum.join(", ") : ""));
    entries[field] = Array.isArray(value) ? Object.freeze([...value]) : value;
  }
  const op = entries as XlsxWorkbookCommand;
  if (op.kind === "xlsx_sheet" && op.action === "create" && op.newName) entries.sheet = op.newName;
  if (op.kind === "xlsx_sheet" && op.action !== "rename") delete entries.newName;
  if (op.kind === "xlsx_structure" && !["rowHeight", "columnWidth"].includes(op.action)) delete entries.size;
  if (op.kind === "xlsx_range") {
    if (op.action !== "autofill") delete entries.target;
    if (op.action !== "replace") {
      delete entries.find;
      delete entries.replacement;
    }
    if (op.action !== "copy" && op.action !== "move") delete entries.destination;
  }
  if ("range" in op && op.range) {
    const { start, end } = rect(op.range);
    const canonical = cellAddressToA1(start);
    entries.range = canonical === cellAddressToA1(end) ? canonical : a1(op.range);
  }

  if ("destination" in op && op.destination) address(op.destination);
  const requireFields = (...keys: string[]) => {
    for (const key of keys) if (entries[key] === undefined) throw new Error("Missing " + key);
  };
  if (op.kind === "xlsx_sheet" && op.action === "rename") requireFields("newName");
  if (op.kind === "xlsx_range") {
    if (op.action === "copy" || op.action === "move") requireFields("destination");
    if (op.action === "autofill") rect(op.target);
    if (op.action === "replace") requireFields("find", "replacement");
  }
  if (op.kind === "xlsx_table") {
    if (op.action === "create") requireFields("range");
    if (["filter", "sort"].includes(op.action)) requireFields("column");
    if (op.action === "filter" && !op.values?.length) throw new Error("Supply filter values.");
  }
  if (op.kind === "xlsx_chart" && op.action === "create") requireFields("range", "chartType", "destination");
  if (op.kind === "xlsx_pivot" && op.action === "create") requireFields("range", "destination", "valueField");
  if (
    op.kind === "xlsx_structure" &&
    ["columnWidth", "rowHeight"].includes(op.action) &&
    (!op.size || op.size <= 0 || op.size > (op.action === "columnWidth" ? 255 : 409))
  )
    throw new Error("Invalid size.");
  if (op.kind === "xlsx_format") {
    const clearFill = op.action === "style" && op.fill === "none";
    for (const color of [op.color, clearFill ? undefined : op.fill, op.borderColor])
      if (color && !/^[a-f0-9]{6}$/i.test(color)) throw new Error("Expected six RGB digits.");
    if (op.size !== undefined && (op.size < 1 || op.size > 409)) throw new Error("Invalid font size.");
    if (op.action === "conditional") requireFields("operator", "value", "fill");
    if (
      op.action === "style" &&
      ![
        op.font,
        op.size,
        op.bold,
        op.italic,
        op.underline,
        op.color,
        op.fill,
        op.border,
        op.align,
        op.vertical,
        op.wrap,
        op.numberFormat,
      ].some((v) => v !== undefined)
    )
      throw new Error("Supply a style.");
  }
  if (op.kind === "xlsx_validate" && op.action !== "clear" && !(op.action === "list" && op.values?.length))
    requireFields("formula");
  if ("operator" in op && (op.operator === "between" || op.operator === "notBetween"))
    requireFields(op.kind === "xlsx_format" ? "value2" : "formula2");
  if (
    op.kind === "xlsx_validate" &&
    op.action === "list" &&
    op.formula &&
    !op.values?.length &&
    op.formula.includes(",") &&
    !op.formula.startsWith("=") &&
    !op.formula.startsWith('"')
  ) {
    entries.values = Object.freeze(op.formula.split(",").map((item) => item.trim()));
    delete entries.formula;
  }
  if (
    op.kind === "xlsx_chart" &&
    op.action === "update" &&
    !op.destination &&
    !op.chartType &&
    op.title === undefined &&
    !op.range
  )
    throw new Error("Supply chart changes.");
  return Object.freeze(op);
}
const nouns = {
  xlsx_chart: "chart",
  xlsx_sheet: "worksheet",
  xlsx_range: "cells",
  xlsx_table: "table",
  xlsx_validate: "validation",
  xlsx_pivot: "pivot table",
  xlsx_format: "formatting",
  xlsx_structure: "layout",
};
const actions: Record<string, string> = {
  style: "Format cells",
  conditional: "Add conditional formatting",
  clearConditional: "Clear conditional formatting",
  rowHeight: "Set row height",
  columnWidth: "Set column width",
  freeze: "Freeze panes",
  unfreeze: "Unfreeze panes",
  filter: "Filter table",
  clearFilter: "Clear table filters",
  sort: "Sort table",
  insertRows: "Insert rows",
  deleteRows: "Delete rows",
  insertColumns: "Insert columns",
  deleteColumns: "Delete columns",
  merge: "Merge cells",
  unmerge: "Unmerge cells",
  list: "Add dropdown",
  uppercase: "Convert to uppercase",
  lowercase: "Convert to lowercase",
  replace: "Replace text",
  trim: "Trim spaces",
};
function words(text: string) {
  return text.replace(/([A-Z])/g, " $1").toLowerCase();
}
export function describeCommand(op: XlsxWorkbookCommand) {
  const { kind, sheet, action, ...options } = op;
  const description =
    actions[action] ??
    (kind === "xlsx_validate" && action !== "clear"
      ? "Set " + words(action) + " validation"
      : action[0].toUpperCase() + action.slice(1) + " " + nouns[kind]);
  const details = Object.entries(options)
    .filter(([k, v]) => k !== "range" && k !== "name" && (!Array.isArray(v) || v.length))
    .map(([k, v]) =>
      k === "fill" && v === "none"
        ? "No fill"
        : typeof v === "boolean"
        ? (v ? "" : "no ") + words(k)
        : words(k) + " " + (Array.isArray(v) ? v.join(", ") : v)
    );
  return {
    label: [sheet, "name" in op ? op.name : "", "range" in op ? op.range : ""].filter(Boolean).join(" · "),
    after: [description, ...details].join(" · "),
  };
}
