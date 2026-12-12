import { cellAddressToA1 as a1 } from "../../range-reference.ts";
import type { XlsxCellAddress as Cell } from "../../types";
import type { Workbook } from "../../duke-sheets/generated/duke_sheets_wasm.js";
import { rect, address, type XlsxWorkbookCommand } from "../commands.ts";
import { attrs, child, children, ensure, add, each, count, Grid, Parts, main } from "./xml.ts";
import { findIntersectingPivot, readPivotTables } from "../../pivots.ts";
import { translate, checked, formulas, rewrite } from "./refs.ts";

export function copyCell(source: Element | undefined, grid: Grid, from: Cell, to: Cell, move = false) {
  const node = grid.set(to, source);
  if (!node) return;
  const f = child(node, "f");
  if (f) {
    if (f.hasAttribute("t") && f.getAttribute("t") !== "normal")
      throw new Error("Grouped formulas cannot be relocated.");
    if (!move) f.textContent = translate(f.textContent!, { row: to.row - from.row, col: to.col - from.col });
  }
}
export function rangeCommand(
  parts: Parts,
  paths: Map<string, string>,
  grid: Grid,
  op: Extract<XlsxWorkbookCommand, { kind: "xlsx_range" }>,
  book: Workbook
) {
  const source = rect(op.range);
  const { start, end } = source;
  const destName = op.targetSheet ?? op.sheet;
  if (!book.sheetNames.includes(destName)) throw new Error("Unknown destination worksheet.");
  function editable(name: string, r: ReturnType<typeof rect>) {
    if (findIntersectingPivot(readPivotTables(book), name, r))
      throw new Error("Pivot output cannot be edited.");
    const ws = book.getSheetByName(name);
    try {
      each(r, ({ row, col }) => {
        if (ws.isMergedSecondary(row, col) || ws.isSpillTarget(row, col) || ws.isSpillSource(row, col))
          throw new Error("Cannot replace a merge or spilled array.");
      });
    } finally {
      ws.free();
    }
  }
  if (op.action !== "copy" && op.action !== "autofill") editable(op.sheet, source);
  const dest = destName === op.sheet ? grid : new Grid(parts.get(paths.get(destName)!));
  const snapshot = new Map<string, Element>();
  if (op.action === "copy" || op.action === "move" || op.action === "autofill") {
    const fill = op.action === "autofill";
    const top = fill ? rect(op.target).start : address(op.destination);
    const delta = { row: top.row - start.row, col: top.col - start.col };
    const target = fill
      ? rect(op.target)
      : { start: top, end: checked({ row: end.row + delta.row, col: end.col + delta.col }) };
    editable(destName, target);
    if (op.action === "move") {
      if (dest !== grid) throw new Error("Use copy and clear for moves across sheets.");
      formulas(parts, paths, (text, sheet) =>
        rewrite(text, sheet, (c, _, name) =>
          name.toLowerCase() === op.sheet.toLowerCase() &&
          c.row >= start.row &&
          c.row <= end.row &&
          c.col >= start.col &&
          c.col <= end.col
            ? { row: c.row + delta.row, col: c.col + delta.col }
            : c
        )
      );
    }
    each(source, (c) => {
      const node = grid.cells.get(a1(c));
      if (node) snapshot.set(a1(c), node.cloneNode(true) as Element);
    });
    if (op.action === "move") each(source, (c) => grid.set(c));
    each(target, (to) => {
      const from = {
        row: start.row + ((to.row - top.row) % (end.row - start.row + 1)),
        col: start.col + ((to.col - top.col) % (end.col - start.col + 1)),
      };
      copyCell(snapshot.get(a1(from)), dest, from, to, op.action === "move");
    });
    dest.finish();
    return;
  }
  const strings = parts.files["xl/sharedStrings.xml"]
    ? children(parts.get("xl/sharedStrings.xml"), "si")
    : [];
  each(source, (c) => {
    const cell = grid.cells.get(a1(c));
    if (!cell) return;
    const f = child(cell, "f");
    if (op.action === "clear") {
      if (f?.getAttribute("t")) throw new Error("Cannot clear a grouped formula.");
      f?.remove();
      child(cell, "v")?.remove();
      child(cell, "is")?.remove();
      cell.removeAttribute("t");
      return;
    }
    const type = cell.getAttribute("t");
    if (f || !["s", "inlineStr", "str"].includes(type ?? "")) return;
    const raw = child(cell, "v")?.textContent;
    const value =
      (type === "s"
        ? strings[Number(raw)]?.textContent
        : type === "inlineStr"
        ? child(cell, "is")?.textContent
        : raw) ?? "";
    if (op.action === "replace" && op.replacement!.length > op.find!.length) {
      const matches = value.split(op.find!).length - 1;
      if (value.length + matches * (op.replacement!.length - op.find!.length) > 32767)
        throw new Error("Text exceeds the cell limit.");
    }
    const next =
      op.action === "trim"
        ? value.trim()
        : op.action === "uppercase"
        ? value.toUpperCase()
        : op.action === "lowercase"
        ? value.toLowerCase()
        : value.split(op.find!).join(op.replacement!);
    if (next.length > 32767) throw new Error("Text exceeds the cell limit.");
    child(cell, "v")?.remove();
    child(cell, "is")?.remove();
    attrs(cell, { t: "inlineStr" });
    add(add(cell, "is"), "t", { "xml:space": "preserve" }).textContent = next;
  });
}

export function tableCommand(
  parts: Parts,
  path: string,
  grid: Grid,
  op: Extract<XlsxWorkbookCommand, { kind: "xlsx_table" }>,
  book: Workbook
) {
  const list = ensure(grid.root, "tableParts");
  const item = children(list, "tablePart").find(
    (e) => parts.get(parts.resolve(path, e).path).getAttribute("name") === op.name
  );
  const sheet = book.getSheetByName(op.sheet);
  try {
    if (op.action === "create") {
      if (!/^[a-zA-Z_][a-zA-Z0-9_.]{0,254}$/.test(op.name) || /^[A-Z]{1,3}[0-9]+$/i.test(op.name))
        throw new Error("Invalid table name.");
      const { start, end } = rect(op.range);
      if (end.row === start.row) throw new Error("Include headers and data.");
      let id = 1;
      for (const file of Object.keys(parts.files).filter((p) => /^xl\/tables\/[^/]+\.xml$/.test(p))) {
        const table = parts.get(file);
        if (table.getAttribute("name")?.toLowerCase() === op.name.toLowerCase())
          throw new Error("Table name already exists.");
        id = Math.max(id, 1 + Number(table.getAttribute("id")));
      }
      for (const e of children(list, "tablePart")) {
        const other = rect(parts.get(parts.resolve(path, e).path).getAttribute("ref")!);
        if (
          start.row <= other.end.row &&
          end.row >= other.start.row &&
          start.col <= other.end.col &&
          end.col >= other.start.col
        )
          throw new Error("Tables overlap.");
      }
      const file = parts.fresh("xl/tables/table");
      const table = attrs(parts.get(file, '<table xmlns="' + main + '"/>'), {
        id,
        name: op.name,
        displayName: op.name,
        ref: op.range!,
        totalsRowShown: 0,
      });
      add(table, "autoFilter", { ref: op.range! });
      const columns = add(table, "tableColumns");
      const seen = new Set();
      for (let col = start.col; col <= end.col; col++) {
        const name = sheet.getFormattedValueAt(start.row, col);
        if (!name || seen.has(name.toLowerCase())) throw new Error("Use distinct, non-empty headers.");
        seen.add(name.toLowerCase());
        add(columns, "tableColumn", { id: col - start.col + 1, name });
      }
      count(columns);
      add(table, "tableStyleInfo", { name: op.style ?? "TableStyleMedium2", showRowStripes: 1 });
      parts.register(file, "spreadsheetml.table");
      add(list, "tablePart", { "r:id": parts.link(path, file, "table") });
      count(list);
      return;
    }
    if (!item) throw new Error("Unknown table.");
    const target = parts.resolve(path, item);
    const table = parts.get(target.path);
    const { start, end } = rect(table.getAttribute("ref")!);
    const bottom = end.row - Number(table.getAttribute("totalsRowCount") ?? 0);
    const col = children(child(table, "tableColumns")!, "tableColumn").findIndex(
      (e) => e.getAttribute("name") === op.column
    );
    const filter =
      child(table, "autoFilter") ??
      add(table, "autoFilter", { ref: table.getAttribute("ref")! }, table.firstElementChild!);
    const filtered = children(filter, "filterColumn");
    if (op.action === "remove" || op.action === "clearFilter") {
      if (filtered.length)
        for (let i = start.row + 1; i <= bottom; i++) grid.rows.get(i)?.removeAttribute("hidden");
      filtered.forEach((e) => e.remove());
      if (op.action === "remove") {
        item.remove();
        target.link.remove();
        parts.removePart(target.path);
        count(list);
      }
      return;
    }
    if (col < 0) throw new Error("Unknown column header.");
    const value = (row: number) => sheet.getFormattedValueAt(row, start.col + col) ?? "";
    if (op.action === "filter") {
      filtered.forEach((e) => e.remove());
      const filters = add(
        add(filter, "filterColumn", { colId: col }, filter.firstElementChild ?? undefined),
        "filters"
      );
      for (const val of op.values!) add(filters, "filter", { val });
      for (let i = start.row + 1; i <= bottom; i++)
        attrs(grid.row(i), { hidden: op.values!.includes(value(i)) ? 0 : 1 });
    } else {
      if (filtered.length) throw new Error("Clear table filters before sorting.");
      const rows = Array.from({ length: bottom - start.row }, (_, i) => i + start.row + 1);
      const values = rows.map((row) => {
        const v = sheet.getCellAt(row, start.col + col);
        try {
          return v.asNumber() ?? value(row);
        } finally {
          v.free();
        }
      });
      rows.sort((a, b) => {
        const x = values[a - start.row - 1],
          y = values[b - start.row - 1];
        return (
          (op.order === "descending" ? -1 : 1) *
          (typeof x === "number" && typeof y === "number"
            ? x - y
            : String(x).localeCompare(String(y), undefined, { numeric: true }))
        );
      });
      const snapshot = new Map<string, Element>();
      each({ start: { row: start.row + 1, col: start.col }, end: { row: bottom, col: end.col } }, (c) => {
        const node = grid.cells.get(a1(c));
        if (node) snapshot.set(a1(c), node.cloneNode(true) as Element);
      });
      rows.forEach((row, i) => {
        for (let col = start.col; col <= end.col; col++)
          copyCell(snapshot.get(a1({ row, col })), grid, { row, col }, { row: i + start.row + 1, col });
      });
      return { start, end };
    }
  } finally {
    sheet.free();
  }
}
