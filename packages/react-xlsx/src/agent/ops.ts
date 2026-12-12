import {
  type Value,
  commands,
  parseCommand,
  type XlsxAgentOperation,
  type XlsxWorkbookCommand,
} from "./commands.ts";
import type { JsonSchema } from "./tool.ts";
import { parseXlsxRange } from "../range-reference.ts";
import type { XlsxCellEdit } from "../types";

const cellFields = {
  setValue: "value",
  setFormula: "formula",
  setFill: "fill",
  setNumberFormat: "numberFormat",
} as const;
const styleFields = [
  "font",
  "size",
  "bold",
  "italic",
  "underline",
  "color",
  "fill",
  "border",
  "borderColor",
  "align",
  "vertical",
  "wrap",
  "numberFormat",
] as const;
const chartFields = ["sourceSheet", "destination", "range", "chartType", "title"] as const;
const pivotFields = [
  "sourceSheet",
  "destination",
  "range",
  "rows",
  "columns",
  "valueField",
  "aggregation",
  "layout",
] as const;
type Command<K extends keyof typeof commands> = Extract<XlsxWorkbookCommand, { kind: K }>;
type Style = Pick<Command<"xlsx_format">, (typeof styleFields)[number]>;
type Inputs = {
  [K in keyof typeof fields]: K extends "style" ? Style : Value<(typeof fields)[K]>;
};
type Field = Exclude<keyof Inputs, "sheet" | "action">;
function cmd<
  K extends keyof typeof commands,
  const R extends readonly Field[],
  const O extends readonly Field[] = []
>(kind: K, action: Command<K>["action"], required: R, optional?: O) {
  return { kind, action, required, optional };
}
const ops = {
  copyRange: cmd("xlsx_range", "copy", ["range", "destination"], ["targetSheet"]),
  moveRange: cmd("xlsx_range", "move", ["range", "destination"]),
  autofill: cmd("xlsx_range", "autofill", ["range", "target"], ["targetSheet"]),
  clearRange: cmd("xlsx_range", "clear", ["range"]),
  trim: cmd("xlsx_range", "trim", ["range"]),
  uppercase: cmd("xlsx_range", "uppercase", ["range"]),
  lowercase: cmd("xlsx_range", "lowercase", ["range"]),
  replaceText: cmd("xlsx_range", "replace", ["range", "find", "replacement"]),
  formatRange: cmd("xlsx_format", "style", ["range", "style"]),
  addConditionalFormat: cmd("xlsx_format", "conditional", ["range", "operator", "value", "fill"], ["value2"]),
  clearConditionalFormat: cmd("xlsx_format", "clearConditional", ["range"]),
  insertRows: cmd("xlsx_structure", "insertRows", ["range"]),
  insertColumns: cmd("xlsx_structure", "insertColumns", ["range"]),
  deleteRows: cmd("xlsx_structure", "deleteRows", ["range"]),
  deleteColumns: cmd("xlsx_structure", "deleteColumns", ["range"]),
  setRowHeight: cmd("xlsx_structure", "rowHeight", ["range", "size"]),
  setColumnWidth: cmd("xlsx_structure", "columnWidth", ["range", "size"]),
  mergeCells: cmd("xlsx_structure", "merge", ["range"]),
  unmergeCells: cmd("xlsx_structure", "unmerge", ["range"]),
  freezePanes: cmd("xlsx_structure", "freeze", ["range"]),
  unfreezePanes: cmd("xlsx_structure", "unfreeze", []),
  createSheet: cmd("xlsx_sheet", "create", []),
  renameSheet: cmd("xlsx_sheet", "rename", ["newName"]),
  deleteSheet: cmd("xlsx_sheet", "delete", []),
  createTable: cmd("xlsx_table", "create", ["name", "range"], ["tableStyle"]),
  sortTable: cmd("xlsx_table", "sort", ["name", "column"], ["order"]),
  filterTable: cmd("xlsx_table", "filter", ["name", "column", "values"]),
  clearTableFilter: cmd("xlsx_table", "clearFilter", ["name"]),
  removeTable: cmd("xlsx_table", "remove", ["name"]),
  createChart: cmd(
    "xlsx_chart",
    "create",
    ["name", "range", "destination", "chartType"],
    ["sourceSheet", "title"]
  ),
  updateChart: cmd("xlsx_chart", "update", ["name"], chartFields),
  removeChart: cmd("xlsx_chart", "remove", ["name"]),
  createPivot: cmd(
    "xlsx_pivot",
    "create",
    ["name", "range", "destination", "valueField"],
    ["sourceSheet", "rows", "columns", "aggregation", "layout"]
  ),
  updatePivot: cmd("xlsx_pivot", "update", ["name"], pivotFields),
  refreshPivot: cmd("xlsx_pivot", "refresh", ["name"]),
  removePivot: cmd("xlsx_pivot", "remove", ["name"]),
  setValidation: cmd(
    "xlsx_validate",
    "list",
    ["range", "validationType"],
    ["values", "operator", "formula", "formula2", "allowBlank"]
  ),
  clearValidation: cmd("xlsx_validate", "clear", ["range"]),
};
type CellOp = keyof typeof cellFields;
type CommandOp = keyof typeof ops;
export type XlsxOpName = CellOp | CommandOp;
export type XlsxOp = { sheet: string } & (
  | {
      [K in CellOp]: { op: K; address: string } & Record<(typeof cellFields)[K], string>;
    }[CellOp]
  | {
      [K in CommandOp]: { op: K } & Required<Pick<Inputs, (typeof ops)[K]["required"][number]>> &
        Partial<Pick<Inputs, NonNullable<(typeof ops)[K]["optional"]>[number]>>;
    }[CommandOp]
);
export const operationNames = Object.keys({ ...cellFields, ...ops }) as XlsxOpName[];
export function operationName(op: XlsxAgentOperation): XlsxOpName {
  if ("cell" in op) return (Object.keys(cellFields) as CellOp[]).find((k) => cellFields[k] === op.kind)!;
  if (op.kind === "xlsx_validate" && op.action !== "clear") return "setValidation";
  return (Object.keys(ops) as CommandOp[]).find(
    (k) => ops[k].kind === op.kind && ops[k].action === op.action
  )!;
}
export function isCellOp(op: string): op is CellOp {
  return Object.hasOwn(cellFields, op);
}
function fieldsFor(name: XlsxOpName) {
  if (isCellOp(name)) return { required: ["address", cellFields[name]], optional: [] };
  return ops[name];
}
const text = { type: "string" } as const;
const fields = {
  ...commands.xlsx_range.properties,
  ...commands.xlsx_sheet.properties,
  ...commands.xlsx_structure.properties,
  ...commands.xlsx_chart.properties,
  ...commands.xlsx_pivot.properties,
  ...commands.xlsx_table.properties,
  ...commands.xlsx_format.properties,
  ...commands.xlsx_validate.properties,
  address: { ...text, description: "One unqualified A1 cell." },
  value: { ...text, description: "Cell input or comparison as text, including numbers." },
  destination: { ...text, description: "Top left destination cell for a copy, move, chart or pivot." },
  target: { ...text, description: "Autofill destination range only." },
  valueField: { ...text, description: "Pivot measure header only." },
  values: {
    ...commands.xlsx_table.properties.values,
    description: "List validation and table filter choices only.",
  },
  fill: { ...text, description: "Six RGB hex digits for a color." },
  validationType: {
    ...text,
    enum: commands.xlsx_validate.properties.action.enum.filter((x) => x !== "clear"),
  },
  tableStyle: text,
  style: {
    type: "object",
    description:
      "Use bold, italic, font, size, color, fill, borders, alignment or number format here. Set fill to 'none' to remove direct fills.",
    additionalProperties: false,
    properties: Object.fromEntries(styleFields.map((k) => [k, commands.xlsx_format.properties[k]])),
  },
} satisfies Record<string, JsonSchema>;
const hints: Partial<Record<XlsxOpName, string>> = {
  setFormula: "Start with =.",
  setFill: "Background color only. Supply six RGB digits or 'none' to remove the fill.",
  formatRange:
    "Set only the requested style fields. False clears a flag. Use six RGB digits for colors or set style.fill to 'none' to clear mixed fills.",
  autofill: "Repeat range across target with relative formulas.",
  freezePanes: "Freeze above and left of range.",
  createChart:
    'Use the full source rectangle including headers. Shape {"op":"createChart","sheet":"<sheet>","name":"<name>","chartType":"column","range":"<A1 range>","destination":"<cell>"}.',
  createPivot:
    'Use exact source headers. Shape {"op":"createPivot","sheet":"<sheet>","name":"<name>","range":"<A1 range>","destination":"<cell>","rows":["<header>"],"valueField":"<measure>","aggregation":"sum"}.',
  setValidation: "Use values for a dropdown or supply formula.",
};
export function editDefinition(names: readonly XlsxOpName[]) {
  const properties: Record<string, JsonSchema> = {
    op: { type: "string", enum: [...names] },
    sheet: fields.sheet,
  };
  const lines = names.map((name) => {
    const { required, optional = [] } = fieldsFor(name);
    for (const key of [...required, ...optional]) properties[key] = fields[key as keyof Inputs];
    return ["-", name, ...required, ...optional.map((k) => k + "?"), hints[name]].filter(Boolean).join(" ");
  });
  const inputSchema: JsonSchema = {
    type: "object",
    additionalProperties: false,
    required: ["ops"],
    properties: {
      ops: {
        type: "array",
        items: {
          type: "object",
          additionalProperties: false,
          required: ["op", "sheet", ...(names.length === 1 ? fieldsFor(names[0]).required : [])],
          properties,
        },
      },
    },
  };
  return {
    inputSchema: structuredClone(inputSchema),
    description: [
      "Send 1–256 ordered operations together. Each needs op and sheet. Use only the listed fields (? optional).",
      ...lines,
    ].join("\n"),
  };
}
export function parseCellEdit(address: unknown, kind: unknown, text: unknown): XlsxCellEdit {
  const parsed = typeof address === "string" && parseXlsxRange(address);
  if (
    !parsed ||
    parsed.kind !== "cells" ||
    parsed.sheetName ||
    String(address).includes(":") ||
    typeof text !== "string" ||
    text.length > 32767
  )
    throw new Error("Each edit requires one A1 address and cell text.");
  const cell = parsed.range.start;
  if (kind === "numberFormat" && text.trim() && text.length <= 255) return { cell, kind, text };
  if (kind === "value") return { cell, kind, text };
  if (kind === "formula" && text.replace(/^=/, "").trim()) return { cell, kind, text };
  if (kind === "fill" && (text === "none" || /^[a-f0-9]{6}$/i.test(text))) return { cell, kind, color: text };
  throw new Error(
    "Expected a value, formula, number format or fill. Use six RGB digits or 'none' for fills."
  );
}
function styleEntries(input: unknown) {
  if (!input || typeof input !== "object" || Array.isArray(input)) throw new Error("Expected an object.");
  return Object.fromEntries(
    Object.entries(input).filter(([key, value]) => {
      if (value === null) return false;
      if (!styleFields.some((k) => k === key)) throw new Error("Unexpected style field " + key + ".");
      return true;
    })
  );
}
export function parseOp(input: unknown, allowed: readonly XlsxOpName[]): XlsxAgentOperation {
  const name = input && typeof input === "object" ? Reflect.get(input, "op") : undefined;
  if (!allowed.includes(name)) throw new Error("Unknown or disabled operation.");
  const op: XlsxOpName = name;
  const { required, optional = [] } = fieldsFor(op);
  const keys = ["op", "sheet", ...required, ...optional];
  const clean = Object.fromEntries(Object.entries(input as object).filter(([, v]) => v !== null));
  const extra = Object.keys(clean).filter((key) => !keys.includes(key));
  const missing = ["sheet", ...required].filter((key) => !Object.hasOwn(clean, key));
  if (extra.length || missing.length)
    throw new Error(
      [
        extra.length ? "Remove " + extra.join(", ") + "." : "",
        missing.length ? "Supply " + missing.join(", ") + "." : "",
        hints[op] ?? "Use only " + keys.join(", ") + ".",
      ]
        .filter(Boolean)
        .join(" ")
    );
  const { sheet, op: _, ...args } = clean;
  if (typeof sheet !== "string" || !sheet.trim()) throw new Error("Missing sheet.");

  if (isCellOp(op)) {
    const kind = cellFields[op];
    const value = args[kind];
    if (kind === "fill" && typeof value !== "string")
      throw new Error("Supply fill as six RGB digits or none.");

    const edit = parseCellEdit(
      args.address,
      kind,
      kind === "value" &&
        ((typeof value === "number" && Number.isFinite(value)) || typeof value === "boolean")
        ? String(value)
        : value
    );
    Object.freeze(edit.cell);
    return Object.freeze({ ...edit, sheet });
  }
  const { kind, action } = ops[op];
  if (op === "formatRange")
    return parseCommand(kind, { action, sheet, range: args.range, ...styleEntries(args.style) });
  if (op === "setValidation") {
    const { validationType, ...rest } = args;
    if (validationType === "clear") throw new Error("Invalid validationType.");
    return parseCommand(kind, { sheet, action: validationType, ...rest });
  }
  if (op === "unfreezePanes") args.range = "A1";
  if (op === "createTable" && args.tableStyle !== undefined) {
    args.style = args.tableStyle;
    delete args.tableStyle;
  }
  return parseCommand(kind, { sheet, action, ...args });
}
