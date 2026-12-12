import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import type { Workbook, Worksheet } from "./duke-sheets/generated/duke_sheets_wasm.js";
import { getFormulaReferences } from "./formula-references.ts";
import { cellAddressToA1, parseXlsxRange } from "./range-reference.ts";
import type { XlsxCellAddress, XlsxCellEdit } from "./types";
import { parseWorkbookXml, serializeWorkbookXml } from "./workbook-xml.ts";
import { normalizeZipEntryNames } from "./zip-entry-names.ts";

export type CellChange = XlsxCellAddress & { sheetIndex: number; kind: XlsxCellEdit["kind"] };

type Archive = Record<string, Uint8Array>;
type Changes = { cell: XlsxCellAddress; content?: boolean; fill?: boolean; numberFormat?: boolean };

function children(parent: Element, name: string) {
  return Array.from(parent.children).filter(
    (child) => child.localName === name && child.namespaceURI === parent.namespaceURI
  );
}

function child(parent: Element, name: string) {
  return children(parent, name)[0] as Element | undefined;
}

function insert(parent: Element, name: string, before: Element | null = null) {
  const qualified = parent.prefix ? parent.prefix + ":" + name : name;
  const element = parent.ownerDocument.createElementNS(parent.namespaceURI, qualified);
  return parent.insertBefore(element, before);
}

function writeXml(archive: Archive, path: string, document: Document) {
  archive[path] = strToU8(serializeWorkbookXml(document).replace(/\r/g, "&#13;"));
}

export function addStyleTable(archive: Archive) {
  const relPath = "xl/_rels/workbook.xml.rels";
  const rels = parseWorkbookXml(strFromU8(archive[relPath]));
  const links = children(rels.documentElement, "Relationship");
  if (links.some((link) => link.getAttribute("Type")?.endsWith("/styles"))) {
    throw new Error("Cannot locate the referenced style table.");
  }
  const source = links.find((link) => link.getAttribute("Type")?.endsWith("/worksheet"));
  const type = source?.getAttribute("Type")?.replace(/worksheet$/, "styles");
  if (!type) throw new Error("Missing worksheet relationship.");
  let id = 1;
  const ids = new Set(links.map((link) => link.getAttribute("Id")));
  while (ids.has("rId" + id)) id++;
  const link = insert(rels.documentElement, "Relationship");
  link.setAttribute("Id", "rId" + id);
  link.setAttribute("Type", type);
  link.setAttribute("Target", "styles.xml");
  writeXml(archive, relPath, rels);
  const types = parseWorkbookXml(strFromU8(archive["[Content_Types].xml"]));
  const override = insert(types.documentElement, "Override");
  override.setAttribute("PartName", "/xl/styles.xml");
  override.setAttribute(
    "ContentType",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"
  );
  writeXml(archive, "[Content_Types].xml", types);
  const namespace = parseWorkbookXml(strFromU8(archive["xl/workbook.xml"])).documentElement.namespaceURI;
  if (!namespace || !/^https?:[a-zA-Z0-9_./:-]+$/.test(namespace))
    throw new Error("Invalid workbook namespace.");
  archive["xl/styles.xml"] = strToU8(`<styleSheet xmlns="${namespace}">
    <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
    <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
    <borders count="1"><border/></borders>
    <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
    <cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
    <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
  </styleSheet>`);
}

function styleWriter(archive: Archive) {
  const path = "xl/styles.xml";
  let document: Document | undefined;
  const cache = new Map<string, string>();
  const colors = new Map<string, number>();
  const formats = new Map<string, number>();

  function update(cell: Element, color?: string, format?: string) {
    if (!color && !format) return;
    if (!archive[path]) addStyleTable(archive);
    document ??= parseWorkbookXml(strFromU8(archive[path]));
    const root = document.documentElement;
    const xfs = child(root, "cellXfs");
    const fills = child(root, "fills");
    if (!xfs || !fills) throw new Error("Incomplete workbook style table.");
    const base = Number(cell.getAttribute("s") ?? 0);
    const key = JSON.stringify([base, color, format]);
    let index = cache.get(key);
    if (index === undefined) {
      const original = children(xfs, "xf")[base];
      if (!original) throw new Error("Unknown cell format.");
      const xf = original.cloneNode(true) as Element;
      if (color) {
        let fillId = color === "none" ? 0 : colors.get(color);
        if (fillId === undefined) {
          fillId = children(fills, "fill").length;
          const pattern = insert(insert(fills, "fill"), "patternFill");
          pattern.setAttribute("patternType", "solid");
          insert(pattern, "fgColor").setAttribute("rgb", "FF" + color.slice(-6).toUpperCase());
          fills.setAttribute("count", String(fillId + 1));
          colors.set(color, fillId);
        }
        xf.setAttribute("fillId", String(fillId));
        xf.setAttribute("applyFill", "1");
      }
      if (format) {
        const list = child(root, "numFmts") ?? insert(root, "numFmts", root.firstElementChild);
        let id = formats.get(format);
        if (id === undefined) {
          const entries = children(list, "numFmt");
          const existing = entries.find((item) => item.getAttribute("formatCode") === format);
          id =
            format === "General"
              ? 0
              : existing
              ? Number(existing.getAttribute("numFmtId"))
              : entries.reduce((max, item) => Math.max(max, Number(item.getAttribute("numFmtId"))), 163) + 1;
          if (!existing && id !== 0) {
            const entry = insert(list, "numFmt");
            entry.setAttribute("numFmtId", String(id));
            entry.setAttribute("formatCode", format);
            list.setAttribute("count", String(entries.length + 1));
          }
          formats.set(format, id);
        }
        xf.setAttribute("numFmtId", String(id));
        xf.setAttribute("applyNumberFormat", "1");
      }
      index = String(children(xfs, "xf").length);
      xfs.appendChild(xf);
      xfs.setAttribute("count", String(Number(index) + 1));
      cache.set(key, index);
    }
    cell.setAttribute("s", index);
  }
  return {
    update,
    save() {
      if (document) writeXml(archive, path, document);
    },
  };
}

function encodeString(value: string) {
  return value
    .replace(/_(?=x[0-9a-f]{4}_)/gi, "_x005F_")
    .replace(
      /[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]/g,
      (char) => "_x" + char.charCodeAt(0).toString(16).toUpperCase().padStart(4, "0") + "_"
    );
}

export function writeContent(sheet: Worksheet, element: Element, { row, col }: XlsxCellAddress, cacheOnly = false) {
  const formula = sheet.getFormulaAt(row, col);
  const value = sheet.getCellAt(row, col);
  try {
    const text = value.is_boolean ? (value.asBoolean() ? "1" : "0") : value.toString();
    const type = value.is_boolean
      ? "b"
      : value.is_error
      ? "e"
      : value.is_text
      ? formula
        ? "str"
        : "inlineStr"
      : "n";
    const previous = child(element, "v");
    if (cacheOnly) {
      if (!formula || value.is_empty) return false;
      const previousType = element.getAttribute("t") ?? "n";
      if (
        previous &&
        previousType === type &&
        (previous.textContent === text || (type === "n" && Number(previous.textContent) === Number(text)))
      )
        return false;
    } else {
      child(element, "f")?.remove();
      child(element, "is")?.remove();
    }
    previous?.remove();
    const end = child(element, "extLst") ?? null;
    if (formula && !cacheOnly) insert(element, "f", end).textContent = formula.replace(/^=/, "");
    if (type === "n" || value.is_empty) element.removeAttribute("t");
    else element.setAttribute("t", type);
    if (type === "inlineStr") {
      const content = insert(insert(element, "is", end), "t");
      content.setAttribute("xml:space", "preserve");
      content.textContent = encodeString(text);
    } else if (!value.is_empty)
      insert(element, "v", end).textContent = value.is_text ? encodeString(text) : text;
    return true;
  } finally {
    value.free();
  }
}

export function affectedFormulas(workbook: Workbook, changes: readonly CellChange[]) {
  const affected = new Map<number, Set<string>>();
  const names = workbook.sheetNames;
  const indices = new Map(names.map((name, index) => [name.toLowerCase(), index]));
  const pending = changes.filter((change) => change.kind === "value" || change.kind === "formula");
  if (!pending.length) return affected;
  type Target = XlsxCellAddress & { sheetIndex: number };
  const direct = new Map<string, Target[]>();
  const ranges = new Map<number, Array<{ start: XlsxCellAddress; end: XlsxCellAddress; target: Target }>>();
  for (const [sheetIndex, name] of names.entries()) {
    const sheet = workbook.getSheet(sheetIndex);
    try {
      for (const { row, col, formula } of sheet.formulaCells ?? []) {
        const target = { sheetIndex, row, col };
        if (!formula) continue;
        for (const ref of getFormulaReferences(formula.startsWith("=") ? formula : "=" + formula, name)) {
          const source = indices.get((ref.sheetName ?? name).toLowerCase());
          if (source === undefined) continue;
          const { start, end } = ref.range;
          if (start.row === end.row && start.col === end.col) {
            const key = source + ":" + cellAddressToA1(start);
            const list = direct.get(key) ?? [];
            list.push(target);
            direct.set(key, list);
          } else {
            const list = ranges.get(source) ?? [];
            list.push({ start, end, target });
            ranges.set(source, list);
          }
        }
      }
    } finally {
      sheet.free();
    }
  }
  const queue: Target[] = [...pending];
  function mark(target: Target) {
    const addresses = affected.get(target.sheetIndex) ?? new Set<string>();
    const address = cellAddressToA1(target);
    if (addresses.has(address)) return;
    addresses.add(address);
    affected.set(target.sheetIndex, addresses);
    queue.push(target);
  }
  for (const cell of queue) {
    const key = cell.sheetIndex + ":" + cellAddressToA1(cell);
    for (const target of direct.get(key) ?? []) mark(target);
    for (const { start, end, target } of ranges.get(cell.sheetIndex) ?? []) {
      if (cell.row >= start.row && cell.row <= end.row && cell.col >= start.col && cell.col <= end.col)
        mark(target);
    }
  }
  return affected;
}

function patchSheet(
  archive: Archive,
  path: string,
  sheet: Worksheet,
  changes: Map<string, Changes>,
  styles: ReturnType<typeof styleWriter>,
  affected?: Set<string>
) {
  const document = parseWorkbookXml(strFromU8(archive[path]));
  const root = document.documentElement;
  const data = child(root, "sheetData");
  if (!data) throw new Error("Missing worksheet data.");
  const rows = new Map<number, Element>();
  const cells = new Map<string, Element>();
  const shared = new Set<string>();
  let rowIndex = 0;
  for (const row of children(data, "row")) {
    rowIndex = Number(row.getAttribute("r") ?? rowIndex + 1);
    rows.set(rowIndex - 1, row);
    let col = 0;
    for (const cell of children(row, "c")) {
      const address = cell.getAttribute("r") ?? cellAddressToA1({ row: rowIndex - 1, col });
      col = (parseXlsxRange(address)?.range.start.col ?? col) + 1;
      cells.set(address, cell);
      if (changes.get(address)?.content) {
        const formula = child(cell, "f");
        if (formula?.getAttribute("t") === "shared") shared.add(formula.getAttribute("si") ?? "");
      }
    }
  }
  let dirty = false;
  const dimension = child(root, "dimension");
  const bounds = parseXlsxRange(dimension?.getAttribute("ref") ?? "")?.range;
  for (const [address, change] of changes) {
    const { row, col } = change.cell;
    let element = cells.get(address);
    if (!element) {
      let parent = rows.get(row);
      if (!parent) {
        const before = children(data, "row").find((item) => Number(item.getAttribute("r")) > row + 1);
        parent = insert(data, "row", before);
        parent.setAttribute("r", String(row + 1));
        rows.set(row, parent);
      }
      parent.removeAttribute("spans");
      const before = children(parent, "c").find(
        (item) => (parseXlsxRange(item.getAttribute("r") ?? "")?.range.start.col ?? -1) > col
      );
      element = insert(parent, "c", before ?? child(parent, "extLst"));
      element.setAttribute("r", address);
      if (bounds) {
        bounds.start.row = Math.min(bounds.start.row, row);
        bounds.start.col = Math.min(bounds.start.col, col);
        bounds.end.row = Math.max(bounds.end.row, row);
        bounds.end.col = Math.max(bounds.end.col, col);
      }
    }
    if (change.content) writeContent(sheet, element, change.cell);
    const style = sheet.getCellStyleAt(row, col);
    const format = style?.numberFormat?.formatString;
    const autoFormat = !element.hasAttribute("s") && (format === "m/d/yy" || format === "0.00E+00");
    styles.update(
      element,
      change.fill ? (style?.fill?.fillType === "solid" ? style.fill.color?.hex : "none") : undefined,
      change.numberFormat || autoFormat ? format : undefined
    );
    dirty = true;
  }
  if (affected || shared.size) {
    for (const [address, element] of cells) {
      if (changes.get(address)?.content) continue;
      const formula = child(element, "f");
      if (!formula) continue;
      const cell = parseXlsxRange(address)?.range.start;
      if (!cell) continue;
      if (formula.getAttribute("t") === "shared" && shared.has(formula.getAttribute("si") ?? "")) {
        const expanded = sheet.getFormulaAt(cell.row, cell.col);
        if (!expanded) throw new Error("Cannot safely split a shared formula.");
        formula.removeAttribute("t");
        formula.removeAttribute("si");
        formula.removeAttribute("ref");
        formula.textContent = expanded.replace(/^=/, "");
        dirty = true;
      }
      if (affected?.has(address) && writeContent(sheet, element, cell, true)) dirty = true;
    }
  }
  if (!dirty) return;
  if (bounds && dimension) {
    const start = cellAddressToA1(bounds.start);
    const end = cellAddressToA1(bounds.end);
    dimension.setAttribute("ref", start === end ? start : start + ":" + end);
  }
  writeXml(archive, path, document);
}

export function saveCellChanges(
  workbook: Workbook,
  input: Uint8Array,
  changes: readonly CellChange[],
  resolveSheets: (archive: Archive) => Array<{ name: string; path: string }>
) {
  if (!changes.length) return input.slice();
  const archive = unzipSync(normalizeZipEntryNames(input));
  const paths = new Map(resolveSheets(archive).map((sheet) => [sheet.name, sheet.path]));
  const styles = styleWriter(archive);
  const sheets = new Map<number, Map<string, Changes>>();
  const affected = affectedFormulas(workbook, changes);
  for (const change of changes) {
    const group = sheets.get(change.sheetIndex) ?? new Map<string, Changes>();
    const address = cellAddressToA1(change);
    const entry = group.get(address) ?? { cell: change };
    if (change.kind === "fill" || change.kind === "numberFormat") entry[change.kind] = true;
    else entry.content = true;
    group.set(address, entry);
    sheets.set(change.sheetIndex, group);
  }
  for (const [index, name] of workbook.sheetNames.entries()) {
    const edits = sheets.get(index);
    const sheet = workbook.getSheet(index);
    try {
      if (!edits && !affected.has(index)) continue;
      const path = paths.get(name);
      if (!path || !archive[path]) throw new Error("Cannot locate the original worksheet.");
      patchSheet(archive, path, sheet, edits ?? new Map(), styles, affected.get(index));
    } finally {
      sheet.free();
    }
  }
  styles.save();
  return zipSync(archive, { level: 6, mtime: new Date(1980, 0, 1) });
}
