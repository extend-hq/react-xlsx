import { zipSync, unzipSync } from "fflate";
import type { Workbook } from "../../duke-sheets/generated/duke_sheets_wasm.js";
import { validateCellEdit, writeCellEdit } from "../../cell-input.ts";
import { affectedFormulas, saveCellChanges, writeContent, type CellChange } from "../../cell-package.ts";
import { findIntersectingPivot, readPivotTables } from "../../pivots.ts";
import { tryRecalculate } from "../../safe-calculate.ts";
import { takeWorkbookXmlRecords } from "../../workbook-xml.ts";
import { normalizeZipEntryNames } from "../../zip-entry-names.ts";
import { cellAddressToA1 } from "../../range-reference.ts";
import {
  address,
  rect,
  parseCommand,
  type XlsxAgentOperation,
  type XlsxWorkbookCommand,
} from "../commands.ts";
import { Grid, Parts, child, children, each, wbPath, type Archive } from "./xml.ts";
import { sheets, structure } from "./structure.ts";
import { format, validation } from "./format.ts";
import { rangeCommand, tableCommand } from "./ranges.ts";
import { chartCommand } from "./chart.ts";
import { pivotCommand } from "./pivot.ts";

function sheetPaths(files: Archive) {
  const parts = new Parts(files);
  return children(child(parts.get(wbPath), "sheets")!, "sheet").map((e) => ({
    name: e.getAttribute("name")!,
    path: parts.resolve(wbPath, e).path,
  }));
}
function calculate(book: Workbook) {
  const result = tryRecalculate(book);
  if (!result.calculated) throw result.error;
}
function refresh(
  bytes: Uint8Array,
  Runtime: typeof Workbook,
  touched: CellChange[],
  previous: Workbook,
  op: XlsxWorkbookCommand
) {
  const book = Runtime.fromBytes(bytes);
  try {
    const names = book.sheetNames;
    let formulas = false;
    const compare = touched.length === 0;
    for (const [sheetIndex, name] of names.entries()) {
      const sheet = book.getSheet(sheetIndex);
      try {
        if (!sheet.formulaCount) continue;
        formulas = true;
        if (!compare) break;
        const prior =
          op.kind === "xlsx_sheet" && op.action === "rename" && op.newName === name ? op.sheet : name;
        const old = previous.getSheetByName(prior);
        try {
          for (const { row, col } of sheet.formulaCells) {
            if (sheet.getFormulaAt(row, col) !== old.getFormulaAt(row, col))
              touched.push({ sheetIndex, row, col, kind: "formula" });
          }
        } finally {
          old.free();
        }
      } finally {
        sheet.free();
      }
    }
    if (!formulas || !touched.length) return bytes;
    const targets = affectedFormulas(book, touched);
    for (const change of touched) {
      const cells = targets.get(change.sheetIndex) ?? new Set<string>();
      cells.add(cellAddressToA1(change));
      targets.set(change.sheetIndex, cells);
    }
    calculate(book);
    const files = unzipSync(bytes),
      parts = new Parts(files);
    let dirty = false;
    for (const { name, path } of sheetPaths(files)) {
      if (!book.sheetNames.includes(name)) continue;
      const selected = targets.get(names.indexOf(name));
      if (!selected) continue;
      const ws = book.getSheetByName(name);
      try {
        if (!ws.formulaCount) continue;
        const root = parts.get(path);
        if (child(root, "sheetProtection")) continue;
        const grid = new Grid(root);
        for (const { row, col } of ws.formulaCells) {
          const key = cellAddressToA1({ row, col });
          if (!selected.has(key)) continue;
          const cell = grid.cells.get(key);
          if (cell && child(cell, "f") && writeContent(ws, cell, { row, col }, true)) dirty = true;
        }
      } finally {
        ws.free();
      }
    }
    if (!dirty) return bytes;
    parts.flush();
    return zipSync(files);
  } finally {
    book.free();
  }
}

export function applyWorkbookCommands(
  Runtime: typeof Workbook,
  source: Uint8Array,
  ops: readonly XlsxAgentOperation[],
  locale = "en-US"
) {
  let bytes: Uint8Array = normalizeZipEntryNames(source);
  if (!ops.length || ops.length > 1024 || ops.filter((op) => !("cell" in op)).length > 64)
    throw new Error("Invalid operation count.");
  try {
    for (let i = 0; i < ops.length; i++) {
      const current = ops[i];
      const files = unzipSync(bytes);
      const paths = new Map(sheetPaths(files).map((s) => [s.name, s.path]));
      const parts = new Parts(files);
      const book = Runtime.fromBytes(bytes);
      try {
        if ("cell" in current) {
          const changes: CellChange[] = [];
          const pivots = readPivotTables(book);
          while (i < ops.length) {
            const edit = ops[i];
            if (!("cell" in edit)) break;
            const name = edit.sheet!;
            const sheetIndex = book.sheetNames.indexOf(name);
            if (sheetIndex < 0) throw new Error("Unknown worksheet.");
            if (child(parts.get(paths.get(name)!), "sheetProtection"))
              throw new Error("Worksheet is protected.");
            const sheet = book.getSheet(sheetIndex);
            try {
              validateCellEdit(
                sheet,
                edit,
                !!findIntersectingPivot(pivots, name, { start: edit.cell, end: edit.cell })
              );
              writeCellEdit(sheet, edit, locale);
              changes.push({ ...edit.cell, sheetIndex, kind: edit.kind });
            } finally {
              sheet.free();
            }
            i++;
          }
          i--;
          calculate(book);
          bytes = saveCellChanges(book, bytes, changes, sheetPaths);
          continue;
        }
        const { kind, ...args } = current;
        const op = parseCommand(kind, args);
        const touched: CellChange[] = [];
        function mark(sheet: string, r: ReturnType<typeof rect>) {
          const sheetIndex = book.sheetNames.indexOf(sheet);
          each(r, (cell) => touched.push({ ...cell, sheetIndex, kind: "value" }));
        }
        if (op.kind === "xlsx_range") {
          const source = rect(op.range);
          if (op.action === "autofill") mark(op.targetSheet ?? op.sheet, rect(op.target));
          else if (op.action === "copy" || op.action === "move") {
            const start = address(op.destination);
            mark(op.targetSheet ?? op.sheet, {
              start,
              end: {
                row: start.row + source.end.row - source.start.row,
                col: start.col + source.end.col - source.start.col,
              },
            });
            if (op.action === "move") mark(op.sheet, source);
          } else mark(op.sheet, source);
        }
        if (op.kind === "xlsx_sheet") sheets(parts, paths, op);
        else {
          const path = paths.get(op.sheet);
          if (!path || !book.sheetNames.includes(op.sheet)) throw new Error("Unknown worksheet.");
          const grid = new Grid(parts.get(path));
          const pivots = readPivotTables(book);
          if (
            op.kind === "xlsx_structure" &&
            /^(insert|delete)/.test(op.action) &&
            pivots.some((p) => p.source.sheet === op.sheet || p.target.sheet === op.sheet)
          )
            throw new Error("Cannot shift a pivot source or output.");
          if (
            ((op.kind === "xlsx_structure" && op.action === "merge") ||
              (op.kind === "xlsx_table" && op.action === "create")) &&
            findIntersectingPivot(pivots, op.sheet, rect(op.range))
          )
            throw new Error("Pivot output cannot be edited.");
          switch (op.kind) {
            case "xlsx_structure":
              structure(parts, paths, grid, op);
              break;
            case "xlsx_format":
              format(parts, grid, op);
              break;
            case "xlsx_validate":
              validation(grid, op);
              break;
            case "xlsx_range":
              rangeCommand(parts, paths, grid, op, book);
              break;
            case "xlsx_table": {
              const sorted = tableCommand(parts, path, grid, op, book);
              if (sorted) mark(op.sheet, sorted);
              break;
            }
            case "xlsx_chart":
              chartCommand(parts, path, grid, op, book);
              break;
            case "xlsx_pivot":
              pivotCommand(parts, path, grid, op, book);
              break;
          }
          if (
            op.kind === "xlsx_format" ||
            op.kind === "xlsx_pivot" ||
            (op.kind === "xlsx_structure" && op.action === "rowHeight")
          )
            grid.finish();
        }
        parts.flush();
        bytes = zipSync(files, { level: 3 });
        if (
          op.kind === "xlsx_range" ||
          (op.kind === "xlsx_table" && op.action === "sort") ||
          (op.kind === "xlsx_structure" && /^(insert|delete)/.test(op.action)) ||
          (op.kind === "xlsx_sheet" && op.action !== "create")
        )
          bytes = refresh(bytes, Runtime, touched, book, op);
      } finally {
        book.free();
      }
    }
    return bytes;
  } finally {
    takeWorkbookXmlRecords();
  }
}
