import { unzipSync } from "fflate";
import type { Workbook } from "../../duke-sheets/generated/duke_sheets_wasm.js";
import { readPivotTables, pivotWorkbook } from "../../pivots.ts";
import { writeContent } from "../../cell-package.ts";
import { rect, type XlsxWorkbookCommand } from "../commands.ts";
import { attrs, children, ensure, add, each, Grid, Parts, resolvePath, wbPath } from "./xml.ts";

export function pivotCommand(
  parts: Parts,
  path: string,
  grid: Grid,
  op: Extract<XlsxWorkbookCommand, { kind: "xlsx_pivot" }>,
  book: Workbook
) {
  const engine = pivotWorkbook(book);
  const existing = readPivotTables(book).find((p) => p.name === op.name);
  if (op.action === "create" ? !!existing : !existing)
    throw new Error(existing ? "Pivot already exists." : "Unknown pivot.");
  if (existing && existing.target.sheet !== op.sheet) throw new Error("Wrong pivot worksheet.");
  if (existing?.unsupportedFeatures.length)
    throw new Error(
      "The engine cannot modify this pivot. Unsupported features include " +
        existing.unsupportedFeatures.join(", ") +
        "."
    );
  const sheet = book.getSheetByName(op.sheet);
  try {
    const links = parts.links(path);
    const previous = children(links, "Relationship").find(
      (e) =>
        e.getAttribute("Type")?.endsWith("/pivotTable") &&
        parts.get(resolvePath(path, e.getAttribute("Target")!)).getAttribute("name") === op.name
    );
    if (existing && !previous) throw new Error("Missing pivot relationship.");
    if (previous) {
      const pathToPivot = resolvePath(path, previous.getAttribute("Target")!);
      const cacheId = parts.get(pathToPivot).getAttribute("cacheId");
      const others = Object.keys(parts.files).filter(
        (p) => p !== pathToPivot && /^xl\/pivotTables\/[^/]+\.xml$/.test(p)
      );
      const cacheList = ensure(parts.get(wbPath), "pivotCaches");
      const cache = children(cacheList, "pivotCache").find((e) => e.getAttribute("cacheId") === cacheId);
      if (cache && !others.some((p) => parts.get(p).getAttribute("cacheId") === cacheId)) {
        const original = parts.resolve(wbPath, cache);
        const records = children(parts.links(original.path), "Relationship").find((e) =>
          e.getAttribute("Type")?.endsWith("/pivotCacheRecords")
        );
        if (records) parts.removePart(resolvePath(original.path, records.getAttribute("Target")!));
        parts.removePart(original.path);
        original.link.remove();
        cache.remove();
        if (!cacheList.children.length) cacheList.remove();
      }
      parts.removePart(pathToPivot);
    }
    if (existing?.outputRange) each(rect(existing.outputRange), (c) => grid.set(c));
    if (op.action === "remove") {
      previous!.remove();
      return;
    }
    const source = {
      sheet: op.sourceSheet ?? existing?.source.sheet ?? op.sheet,
      range: op.range ?? existing!.source.range,
    };
    const target = { sheet: op.sheet, cell: op.destination ?? existing!.target.cell };
    const fields = engine.getPivotSourceFields(source);
    function index(name: string) {
      const field = fields.find((f) => f.name === name);
      if (!field) throw new Error("Unknown pivot field " + name);
      return field.index;
    }
    const axis = (name: string) => ({
      field: index(name),
      sort: "ascending" as const,
      subtotals: false,
      collapsed: [],
    });
    const aggregation = op.aggregation ?? existing?.values[0]?.aggregation ?? "sum";
    const values = op.valueField
      ? [
          {
            field: index(op.valueField),
            aggregation,
            name: aggregation + " of " + op.valueField,
            showAs: "normal" as const,
          },
        ]
      : existing!.values.map((v) => ({
          ...v,
          aggregation: op.aggregation ?? v.aggregation,
          name:
            op.aggregation && v.name === v.aggregation + " of " + fields[v.field]?.name
              ? op.aggregation + " of " + fields[v.field].name
              : v.name,
        }));
    const report =
      op.action === "refresh"
        ? engine.refreshPivotTable(existing!.id)
        : engine.upsertPivotTable({
            ...existing,
            name: op.name,
            source,
            target,
            rows: op.rows?.map(axis) ?? existing?.rows ?? [],
            columns: op.columns?.map(axis) ?? existing?.columns ?? [],
            values,
            layout: op.layout ?? existing?.layout ?? "compact",
          });
    if (!report.outputRange) throw new Error("No pivot output.");
    each(rect(report.outputRange), (c) => writeContent(sheet, grid.cell(c), c));
    const src = new Parts(unzipSync(book.saveXlsxBytes()));
    const pivot = Object.keys(src.files).find(
      (k) => /^xl\/pivotTables\/[^/]+\.xml$/.test(k) && src.get(k).getAttribute("name") === op.name
    );
    if (!pivot) throw new Error("No exported pivot.");
    const linked = (file: string, kind: string) => {
      const item = children(src.links(file), "Relationship").find((e) =>
        e.getAttribute("Type")?.endsWith("/" + kind)
      );
      if (!item) throw new Error("Missing pivot cache.");
      return resolvePath(file, item.getAttribute("Target")!);
    };
    const cache = linked(pivot, "pivotCacheDefinition"),
      records = linked(cache, "pivotCacheRecords");
    const wb = parts.get(wbPath);
    const caches =
      children(wb, "pivotCaches")[0] ??
      add(
        wb,
        "pivotCaches",
        {},
        Array.from(wb.children).find((e) =>
          [
            "smartTagPr",
            "smartTagTypes",
            "webPublishing",
            "fileRecoveryPr",
            "webPublishObjects",
            "extLst",
          ].includes(e.localName)
        )
      );
    const cid =
      children(caches, "pivotCache").reduce((max, e) => Math.max(max, Number(e.getAttribute("cacheId"))), 0) +
      1;
    const p = previous
      ? resolvePath(path, previous.getAttribute("Target")!)
      : parts.fresh("xl/pivotTables/pivotTable");
    const c = parts.fresh("xl/pivotCache/pivotCacheDefinition"),
      r = parts.fresh("xl/pivotCache/pivotCacheRecords");
    parts.docs.delete(p);
    parts.files[p] = src.files[pivot];
    parts.files[c] = src.files[cache];
    parts.files[r] = src.files[records];
    attrs(parts.get(p), { cacheId: cid });
    parts.register(p, "spreadsheetml.pivotTable");
    parts.register(c, "spreadsheetml.pivotCacheDefinition");
    parts.register(r, "spreadsheetml.pivotCacheRecords");
    if (!previous) parts.link(path, p, "pivotTable");
    for (const e of children(parts.links(p), "Relationship"))
      if (e.getAttribute("Type")?.endsWith("/pivotCacheDefinition")) e.remove();
    parts.link(p, c, "pivotCacheDefinition");
    attrs(parts.get(c), { "r:id": parts.link(c, r, "pivotCacheRecords") });
    add(caches, "pivotCache", { cacheId: cid, "r:id": parts.link(wbPath, c, "pivotCacheDefinition") });
  } finally {
    sheet.free();
  }
}
