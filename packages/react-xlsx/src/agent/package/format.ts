import { addStyleTable } from "../../cell-package.ts";
import { rect, type XlsxWorkbookCommand } from "../commands.ts";
import { add, attrs, child, children, ensure, all, count, each, type Parts, type Grid } from "./xml.ts";

export function format(parts: Parts, grid: Grid, op: Extract<XlsxWorkbookCommand, { kind: "xlsx_format" }>) {
  const path = "xl/styles.xml";
  if (!parts.files[path]) addStyleTable(parts.files);
  const root = parts.get(path);
  const sheet = grid.root;
  if (op.action === "clearConditional") {
    for (const rule of children(sheet, "conditionalFormatting"))
      if (rule.getAttribute("sqref") === op.range) rule.remove();
    return;
  }
  function append(list: Element, node: Element) {
    const index = list.children.length;
    list.appendChild(node);
    count(list);
    return index;
  }
  if (op.action === "conditional") {
    const dxfs =
      child(root, "dxfs") ??
      add(
        root,
        "dxfs",
        {},
        Array.from(root.children).find((e) => ["tableStyles", "colors", "extLst"].includes(e.localName))
      );
    const id = dxfs.children.length;
    const pattern = add(add(add(dxfs, "dxf"), "fill"), "patternFill");
    add(pattern, "bgColor", { rgb: "FF" + op.fill });
    count(dxfs);
    const priority =
      all(sheet, "cfRule").reduce((max, e) => Math.max(max, Number(e.getAttribute("priority"))), 0) + 1;
    const rule = add(add(sheet, "conditionalFormatting", { sqref: op.range }), "cfRule", {
      type: "cellIs",
      operator: op.operator!,
      dxfId: id,
      priority,
    });
    add(rule, "formula").textContent = op.value!.replace(/^=/, "");
    if (op.value2) add(rule, "formula").textContent = op.value2.replace(/^=/, "");
    return;
  }
  const xfs = ensure(root, "cellXfs");
  const cache = new Map<number, number>();
  function style(base: number) {
    const old = children(xfs, "xf")[base];
    if (!old) throw new Error("Missing cell style.");
    const xf = old.cloneNode(true) as Element;
    if (
      op.bold !== undefined ||
      op.italic !== undefined ||
      op.underline !== undefined ||
      op.font ||
      op.color ||
      op.size
    ) {
      const fonts = ensure(root, "fonts");
      const font = children(fonts, "font")[Number(xf.getAttribute("fontId"))].cloneNode(true) as Element;
      for (const [key, val] of [
        ["b", op.bold],
        ["i", op.italic],
        ["u", op.underline],
        ["name", op.font],
        ["sz", op.size],
        ["color", op.color],
      ] as const) {
        if (val === undefined) continue;
        child(font, key)?.remove();
        if (val !== false)
          add(font, key, key === "color" ? { rgb: "FF" + val } : val === true ? {} : { val });
      }
      if (op.font) child(font, "scheme")?.remove();
      attrs(xf, { fontId: append(fonts, font), applyFont: 1 });
    }
    if (op.fill === "none") {
      attrs(xf, { fillId: 0, applyFill: 1 });
    } else if (op.fill) {
      const fills = ensure(root, "fills");
      attrs(xf, { fillId: fills.children.length, applyFill: 1 });
      add(add(add(fills, "fill"), "patternFill", { patternType: "solid" }), "fgColor", {
        rgb: "FF" + op.fill,
      });
      count(fills);
    }
    if (op.border) {
      const borders = ensure(root, "borders");
      attrs(xf, { borderId: borders.children.length, applyBorder: 1 });
      const border = add(borders, "border");
      for (const side of ["left", "right", "top", "bottom"])
        if (op.border === "none") add(border, side);
        else
          add(add(border, side, { style: op.border }), "color", { rgb: "FF" + (op.borderColor ?? "000000") });
      count(borders);
    }
    if (op.align || op.vertical || op.wrap !== undefined) {
      const al = child(xf, "alignment") ?? add(xf, "alignment", {}, xf.firstElementChild ?? undefined);
      if (op.align) attrs(al, { horizontal: op.align });
      if (op.vertical) attrs(al, { vertical: op.vertical });
      if (op.wrap !== undefined) attrs(al, { wrapText: Number(op.wrap) });
      attrs(xf, { applyAlignment: 1 });
    }
    if (op.numberFormat) {
      const list = child(root, "numFmts") ?? add(root, "numFmts", {}, root.firstElementChild!);
      const items = children(list, "numFmt");
      const existing = items.find((e) => e.getAttribute("formatCode") === op.numberFormat);
      let id = Number(existing?.getAttribute("numFmtId"));
      if (!existing && op.numberFormat !== "General") {
        id = items.reduce((max, e) => Math.max(max, Number(e.getAttribute("numFmtId"))), 163) + 1;
        add(list, "numFmt", { numFmtId: id, formatCode: op.numberFormat });
        count(list);
      }
      attrs(xf, { numFmtId: id, applyNumberFormat: 1 });
    }
    return append(xfs, xf);
  }
  each(rect(op.range), (cell) => {
    const node = grid.cell(cell),
      base = Number(node.getAttribute("s"));
    if (!cache.has(base)) cache.set(base, style(base));
    attrs(node, { s: cache.get(base)! });
  });
}
export function validation(grid: Grid, op: Extract<XlsxWorkbookCommand, { kind: "xlsx_validate" }>) {
  const list = ensure(grid.root, "dataValidations");
  for (const rule of children(list, "dataValidation"))
    if (rule.getAttribute("sqref") === op.range) rule.remove();
  if (op.action !== "clear") {
    const rule = add(list, "dataValidation", {
      type: op.action,
      sqref: op.range,
      allowBlank: Number(op.allowBlank ?? true),
      showErrorMessage: 1,
    });
    if (op.action !== "list" && op.action !== "custom") attrs(rule, { operator: op.operator ?? "equal" });
    let formula = op.formula?.replace(/^=/, "");
    if (op.action === "list" && op.values?.length) {
      if (op.values.some((v) => !v || /[,"]/.test(v)) || op.values.join(",").length > 253)
        throw new Error("Use a source range for this dropdown.");
      formula = '"' + op.values.join(",") + '"';
    }
    add(rule, "formula1").textContent = formula!;
    if (op.formula2) add(rule, "formula2").textContent = op.formula2.replace(/^=/, "");
  }
  count(list);
}
