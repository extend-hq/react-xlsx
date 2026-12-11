import { strFromU8, strToU8 } from "fflate";
import { parseWorkbookXml, serializeWorkbookXml } from "../../workbook-xml.ts";
import { cellAddressToA1 as a1, parseXlsxRange } from "../../range-reference.ts";
import { address } from "../commands.ts";
import type { XlsxCellAddress as Cell, XlsxCellRange } from "../../types";
export const main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
export const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
export type Archive = Record<string, Uint8Array>;
export const children = (p: Element, n: string) => Array.from(p.children).filter((e) => e.localName === n);
export const child = (p: Element, n: string): Element | undefined => children(p, n)[0];
export const all = (p: Element, n: string) =>
  Array.from(p.getElementsByTagName("*")).filter((e) => e.localName === n);
export function attrs(e: Element, values: Record<string, string | number>) {
  for (const [k, v] of Object.entries(values))
    if (k === "r:id") e.setAttributeNS(rel, k, String(v));
    else e.setAttribute(k, String(v));
  return e;
}
const order =
  "sheetPr dimension sheetViews sheetFormatPr cols sheetData sheetCalcPr sheetProtection protectedRanges scenarios autoFilter sortState dataConsolidate customSheetViews mergeCells phoneticPr conditionalFormatting dataValidations hyperlinks printOptions pageMargins pageSetup headerFooter rowBreaks colBreaks customProperties cellWatches ignoredErrors smartTags drawing legacyDrawing legacyDrawingHF picture oleObjects controls webPublishItems tableParts extLst".split(
    " "
  );
export function add(
  parent: Element,
  n: string,
  values: Record<string, string | number> = {},
  before?: Element
) {
  const el = parent.ownerDocument.createElementNS(
    parent.namespaceURI,
    parent.prefix ? parent.prefix + ":" + n : n
  );
  if (parent.localName === "worksheet")
    before = Array.from(parent.children).find((e) => order.indexOf(e.localName) > order.indexOf(n));
  return attrs(parent.insertBefore(el, before ?? null), values);
}
export function ensure(parent: Element, n: string) {
  return child(parent, n) ?? add(parent, n);
}
export function count(el: Element) {
  el.setAttribute("count", String(el.children.length));
  if (!el.children.length) el.remove();
}
export const wbPath = "xl/workbook.xml";
const relPath = (path: string) => path.replace(/([^/]+)$/, "_rels/$1.rels");
export class Parts {
  versions = new Map<string, number>();
  docs = new Map<string, Document>();
  constructor(files: Archive) {
    this.files = files;
  }
  files: Archive;
  get(path: string, initial?: string) {
    let doc = this.docs.get(path);
    if (!doc) {
      const src = this.files[path] ? strFromU8(this.files[path]) : initial;
      if (!src) throw new Error("Missing workbook part: " + path);
      doc = parseWorkbookXml(src);
      if (this.files[path]) this.versions.set(path, (doc as Document & { version: number }).version);
      this.docs.set(path, doc);
    }
    return doc.documentElement;
  }
  flush() {
    for (const [path, doc] of this.docs)
      if (this.versions.get(path) !== (doc as Document & { version: number }).version)
        this.files[path] = strToU8(serializeWorkbookXml(doc).replace(/\r/g, "&#13;"));
    this.docs.clear();
  }
  fresh(base: string) {
    let i = 1;
    while (this.files[base + i + ".xml"] || this.docs.has(base + i + ".xml")) i++;
    return base + i + ".xml";
  }
  removePart(path: string) {
    for (const key of [path, relPath(path)]) {
      this.docs.delete(key);
      this.versions.delete(key);
      delete this.files[key];
    }
    for (const e of children(this.get("[Content_Types].xml"), "Override"))
      if (e.getAttribute("PartName") === "/" + path) e.remove();
  }
  register(path: string, kind: string) {
    const types = this.get("[Content_Types].xml");
    if (!children(types, "Override").some((e) => e.getAttribute("PartName") === "/" + path))
      add(types, "Override", {
        PartName: "/" + path,
        ContentType: "application/vnd.openxmlformats-officedocument." + kind + "+xml",
      });
  }
  links(path: string) {
    return this.get(
      relPath(path),
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>'
    );
  }
  link(path: string, target: string, kind: string) {
    const links = this.links(path);
    let i = 1;
    const ids = new Set(children(links, "Relationship").map((e) => e.getAttribute("Id")));
    while (ids.has("rId" + i)) i++;
    const id = "rId" + i;
    add(links, "Relationship", { Type: rel + "/" + kind, Id: id, Target: "/" + target });
    return id;
  }
  resolve(path: string, node: Element) {
    const id = node.getAttributeNS(rel, "id") ?? node.getAttribute("r:id");
    const link = children(this.links(path), "Relationship").find((e) => e.getAttribute("Id") === id);
    if (!link || link.getAttribute("TargetMode") === "External")
      throw new Error("Missing local worksheet relationship.");
    return { link, path: resolvePath(path, link.getAttribute("Target")!) };
  }
}
export function resolvePath(path: string, target: string) {
  const parts = target.startsWith("/") ? [] : path.split("/").slice(0, -1);
  for (const part of target.split("/"))
    if (part === "..") parts.pop();
    else if (part && part !== ".") parts.push(part);
  return parts.join("/");
}
export function each(r: XlsxCellRange, fn: (cell: Cell) => void) {
  for (let row = r.start.row; row <= r.end.row; row++)
    for (let col = r.start.col; col <= r.end.col; col++) fn({ row, col });
}
export class Grid {
  root: Element;
  data: Element;
  maxRow = -1;
  maxCol = new Map<number, number>();
  rows = new Map<number, Element>();
  cells = new Map<string, Element>();
  constructor(root: Element) {
    this.root = root;
    if (child(root, "sheetProtection")) throw new Error("Worksheet is protected.");
    this.data = ensure(root, "sheetData");
    for (const row of children(this.data, "row")) {
      if (!row.hasAttribute("r")) throw new Error("Implicit row numbers are unsupported.");
      const i = Number(row.getAttribute("r")) - 1;
      this.rows.set(i, row);
      this.maxRow = Math.max(this.maxRow, i);
      for (const c of children(row, "c")) {
        if (!c.hasAttribute("r")) throw new Error("Implicit cell addresses are unsupported.");
        const key = c.getAttribute("r")!;
        this.cells.set(key, c);
        this.maxCol.set(i, Math.max(this.maxCol.get(i) ?? -1, address(key).col));
      }
    }
  }
  row(i: number) {
    let row = this.rows.get(i);
    if (!row) {
      const before =
        i > this.maxRow
          ? undefined
          : children(this.data, "row").find((r) => Number(r.getAttribute("r")) > i + 1);
      row = add(this.data, "row", { r: i + 1 }, before);
      this.rows.set(i, row);
      this.maxRow = Math.max(i, this.maxRow);
    }
    return row;
  }
  set(cell: Cell, node?: Element) {
    const key = a1(cell);
    this.cells.get(key)?.remove();
    this.cells.delete(key);
    if (!node) return;
    const row = this.row(cell.row);
    row.removeAttribute("spans");
    const before =
      cell.col > (this.maxCol.get(cell.row) ?? -1)
        ? undefined
        : children(row, "c").find((c) => address(c.getAttribute("r")!).col > cell.col);
    this.maxCol.set(cell.row, Math.max(this.maxCol.get(cell.row) ?? -1, cell.col));
    const newCell = row.ownerDocument.importNode(node, true) as Element;
    newCell.setAttribute("r", key);
    row.insertBefore(
      newCell,
      before ??
        ((row.childNodes[row.childNodes.length - 1] as Element | undefined)?.localName === "extLst"
          ? child(row, "extLst")!
          : null)
    );
    this.cells.set(key, newCell);
    return newCell;
  }
  cell(c: Cell) {
    return (
      this.cells.get(a1(c)) ??
      this.set(c, this.data.ownerDocument.createElementNS(this.data.namespaceURI, "c"))!
    );
  }
  finish() {
    const dim = child(this.root, "dimension");
    if (!dim) return;
    const bounds = parseXlsxRange(dim.getAttribute("ref") ?? "")?.range ?? {
      start: { row: 0, col: 0 },
      end: { row: 0, col: 0 },
    };
    for (const key of this.cells.keys()) {
      const { row, col } = address(key);
      bounds.start.row = Math.min(row, bounds.start.row);
      bounds.start.col = Math.min(col, bounds.start.col);
      bounds.end.row = Math.max(row, bounds.end.row);
      bounds.end.col = Math.max(col, bounds.end.col);
    }
    dim.setAttribute("ref", a1(bounds.start) + ":" + a1(bounds.end));
  }
}
