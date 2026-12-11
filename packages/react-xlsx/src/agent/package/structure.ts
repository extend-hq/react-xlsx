import { cellAddressToA1 as a1, parseXlsxRange } from "../../range-reference.ts";
import type { XlsxCellAddress as Cell } from "../../types";
import { rect, address, type XlsxWorkbookCommand } from "../commands.ts";
import { attrs, child, children, ensure, add, all, count, Grid, Parts, main, wbPath } from "./xml.ts";
import { checked, formulas, rewrite } from "./refs.ts";

export function sheets(
  parts: Parts,
  paths: Map<string, string>,
  op: Extract<XlsxWorkbookCommand, { kind: "xlsx_sheet" }>
) {
  const wb = parts.get(wbPath);
  if (child(wb, "workbookProtection")) throw new Error("Workbook structure is protected.");
  const list = child(wb, "sheets")!;
  const entries = children(list, "sheet");
  const current = entries.find((e) => e.getAttribute("name") === op.sheet);
  const next = op.action === "create" ? op.sheet : op.newName;
  if (
    op.action !== "delete" &&
    (!next ||
      next.length > 31 ||
      /[\\/?*\[\]:]|^'|'$/.test(next) ||
      entries.some((e) => e.getAttribute("name")!.toLowerCase() === next.toLowerCase()))
  )
    throw new Error("Invalid or duplicate sheet name.");
  if (op.action === "create") {
    const path = parts.fresh("xl/worksheets/sheet");
    parts.get(path, '<worksheet xmlns="' + main + '"><sheetData/></worksheet>');
    const sheetId = entries.reduce((max, e) => Math.max(max, Number(e.getAttribute("sheetId"))), 0) + 1;
    add(list, "sheet", { sheetId, name: op.sheet, "r:id": parts.link(wbPath, path, "worksheet") });
    parts.register(path, "spreadsheetml.worksheet");
    return;
  }
  if (!current || !paths.has(op.sheet)) throw new Error("Unknown worksheet.");
  const remove = op.action === "delete";
  if (remove) {
    if (
      !entries.some(
        (e) => e !== current && (!e.getAttribute("state") || e.getAttribute("state") === "visible")
      )
    )
      throw new Error("Keep a visible worksheet.");
    const index = entries.indexOf(current);
    for (const e of all(wb, "definedName")) {
      if (!e.hasAttribute("localSheetId")) continue;
      const id = Number(e.getAttribute("localSheetId"));
      if (id === index) e.remove();
      else if (id > index) attrs(e, { localSheetId: id - 1 });
    }
    for (const view of all(wb, "workbookView")) {
      const i = Number(view.getAttribute("activeTab"));
      if (i >= index) attrs(view, { activeTab: Math.max(0, i - 1) });
    }
    const target = parts.resolve(wbPath, current);
    target.link.remove();
    current.remove();
    parts.removePart(target.path);
  } else attrs(current, { name: next! });
  for (const file of Object.keys(parts.files).filter((p) =>
    p.startsWith("xl/pivotCache/pivotCacheDefinition")
  )) {
    for (const src of all(parts.get(file), "worksheetSource"))
      if (src.getAttribute("sheet") === op.sheet) {
        if (remove) throw new Error("Remove dependent pivots first.");
        attrs(src, { sheet: next! });
      }
  }
  formulas(parts, paths, (text, sheet) =>
    rewrite(
      text,
      sheet,
      (c) => c,
      (name) => (name.toLowerCase() === op.sheet.toLowerCase() ? (remove ? null : next!) : name)
    )
  );
}
export function structure(
  parts: Parts,
  paths: Map<string, string>,
  grid: Grid,
  op: Extract<XlsxWorkbookCommand, { kind: "xlsx_structure" }>
) {
  const { start, end } = rect(op.range);
  const root = grid.root;
  if (op.action === "freeze" || op.action === "unfreeze") {
    const views = ensure(root, "sheetViews");
    const view = child(views, "sheetView") ?? add(views, "sheetView", { workbookViewId: 0 });
    child(view, "pane")?.remove();
    for (const selection of children(view, "selection")) selection.remove();
    if (op.action === "freeze" && (start.row || start.col)) {
      const pane = start.row ? (start.col ? "bottomRight" : "bottomLeft") : "topRight";
      add(
        view,
        "pane",
        {
          state: "frozen",
          topLeftCell: a1(start),
          activePane: pane,
          ...(start.col ? { xSplit: start.col } : {}),
          ...(start.row ? { ySplit: start.row } : {}),
        },
        view.firstElementChild ?? undefined
      );
      add(view, "selection", { pane, activeCell: a1(start), sqref: a1(start) });
    }
    return;
  }
  if (op.action === "merge" || op.action === "unmerge") {
    const merges = ensure(root, "mergeCells");
    const ref = a1(start) + ":" + a1(end);
    for (const node of children(merges, "mergeCell")) {
      const r = rect(node.getAttribute("ref")!);
      if (op.action === "unmerge" && node.getAttribute("ref") === ref) node.remove();
      if (
        op.action === "merge" &&
        r.end.row >= start.row &&
        r.start.row <= end.row &&
        r.end.col >= start.col &&
        r.start.col <= end.col
      )
        throw new Error("Merged ranges overlap.");
    }
    if (op.action === "merge") {
      if (a1(start) === a1(end)) throw new Error("Select multiple cells to merge.");
      for (const [key, cell] of grid.cells) {
        const c = address(key);
        if (
          key !== a1(start) &&
          c.row >= start.row &&
          c.row <= end.row &&
          c.col >= start.col &&
          c.col <= end.col &&
          ["f", "v", "is"].some((k) => child(cell, k))
        )
          throw new Error("Clear secondary cells before merging.");
      }
      add(merges, "mergeCell", { ref });
    }
    count(merges);
    return;
  }
  if (op.action === "rowHeight") {
    for (let i = start.row; i <= end.row; i++) attrs(grid.row(i), { ht: op.size!, customHeight: 1 });
    return;
  }
  if (op.action === "columnWidth") {
    const cols = ensure(root, "cols");
    const entries = children(cols, "col");
    let cursor = start.col + 1;
    for (const col of entries) {
      const min = Number(col.getAttribute("min")),
        max = Number(col.getAttribute("max"));
      if (max < cursor || min > end.col + 1) continue;
      if (cursor < min) add(cols, "col", { min: cursor, max: min - 1, width: op.size!, customWidth: 1 }, col);
      if (min < cursor) cols.insertBefore(attrs(col.cloneNode(true) as Element, { max: cursor - 1 }), col);
      const last = Math.min(max, end.col + 1);
      cols.insertBefore(
        attrs(col.cloneNode(true) as Element, {
          min: Math.max(min, cursor),
          max: last,
          width: op.size!,
          customWidth: 1,
        }),
        col
      );
      if (last < max) attrs(col, { min: last + 1 });
      else col.remove();
      cursor = last + 1;
    }
    if (cursor <= end.col + 1)
      add(
        cols,
        "col",
        { min: cursor, max: end.col + 1, width: op.size!, customWidth: 1 },
        children(cols, "col").find((e) => Number(e.getAttribute("min")) > end.col + 1)
      );
    return;
  }
  const axis = op.action.endsWith("Rows") ? "row" : "col";
  const remove = op.action.startsWith("delete");
  const at = start[axis],
    last = end[axis],
    delta = last - at + 1;
  function shift(i: number) {
    return i < at ? i : !remove ? i + delta : i > last ? i - delta : null;
  }
  function move(cell: Cell) {
    const n = shift(cell[axis]);
    return n === null ? null : checked({ ...cell, [axis]: n });
  }
  if (
    child(root, "tableParts") ||
    child(root, "drawing") ||
    child(root, "legacyDrawing") ||
    all(root, "f").some((e) => e.hasAttribute("t"))
  )
    throw new Error("Cannot safely shift tables, drawings or grouped formulas.");
  formulas(parts, paths, (text, sheet) =>
    rewrite(text, sheet, (cell, _, name, isEnd, ref) => {
      if (
        name.toLowerCase() !== op.sheet.toLowerCase() ||
        (axis === "row" && ref.kind === "columns") ||
        (axis === "col" && ref.kind === "rows")
      )
        return cell;
      const moved = move(cell);
      if (moved) return moved;
      if (!isEnd && ref.range.end[axis] > last) return { ...cell, [axis]: at };
      if (isEnd && ref.range.start[axis] < at) return { ...cell, [axis]: at - 1 };
      return null;
    })
  );
  for (const [i, row] of grid.rows) {
    const target = axis === "row" ? shift(i) : i;
    if (target === null) {
      row.remove();
      continue;
    }
    attrs(row, { r: target + 1 });
    row.removeAttribute("spans");
    for (const c of children(row, "c")) {
      const next = move(address(c.getAttribute("r")!));
      if (next) attrs(c, { r: a1(next) });
      else c.remove();
    }
  }
  if (axis === "col")
    for (const col of all(root, "col")) {
      const lo = Number(col.getAttribute("min")) - 1,
        hi = Number(col.getAttribute("max")) - 1;
      if (remove && lo >= at && hi <= last) col.remove();
      else attrs(col, { min: (shift(lo) ?? at) + 1, max: (shift(hi) ?? at - 1) + 1 });
    }
  for (const el of Array.from(root.getElementsByTagName("*"))) {
    for (const attr of ["ref", "sqref", "activeCell", "topLeftCell"]) {
      const value = el.getAttribute(attr);
      if (!value) continue;
      const ranges = value.split(/\s+/).flatMap((ref) => {
        const r = parseXlsxRange(ref)?.range;
        if (!r) return [ref];
        const from = move(r.start),
          to = move(r.end);
        if (!from && !to) return [];
        const left = from ?? { ...r.start, [axis]: at },
          right = to ?? { ...r.end, [axis]: at - 1 };
        return [ref.includes(":") ? a1(left) + ":" + a1(right) : a1(left)];
      });
      if (ranges.length) attrs(el, { [attr]: ranges.join(" ") });
      else if (attr === "activeCell" || el.localName === "selection") attrs(el, { [attr]: "A1" });
      else el.remove();
    }
  }
  for (const name of ["dataValidations", "mergeCells"]) {
    const list = child(root, name);
    if (list) count(list);
  }
}
