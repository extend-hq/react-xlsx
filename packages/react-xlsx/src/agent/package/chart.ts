import { unzipSync } from "fflate";
import type { Workbook, ChartSeriesInput } from "../../duke-sheets/generated/duke_sheets_wasm.js";
import { cellAddressToA1 as a1 } from "../../range-reference.ts";
import { rect, address, type XlsxWorkbookCommand } from "../commands.ts";
import { attrs, child, all, add, Grid, Parts } from "./xml.ts";
import { quote, checked } from "./refs.ts";

export function chartCommand(
  parts: Parts,
  path: string,
  grid: Grid,
  op: Extract<XlsxWorkbookCommand, { kind: "xlsx_chart" }>,
  book: Workbook
) {
  const sheet = book.getSheetByName(op.sheet);
  const scratch = new (book.constructor as typeof Workbook)();
  const output = scratch.getSheet(0);
  try {
    const existing = sheet.charts.find((c) => c.name === op.name);
    if (op.action === "create" ? !!existing : !existing)
      throw new Error(existing ? "Chart already exists." : "Unknown chart.");
    const link = child(grid.root, "drawing");
    const drawingPath = link ? parts.resolve(path, link).path : parts.fresh("xl/drawings/drawing");
    const drawing = parts.get(
      drawingPath,
      '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"/>'
    );
    if (!link) {
      add(grid.root, "drawing", { "r:id": parts.link(path, drawingPath, "drawing") });
      parts.register(drawingPath, "drawing");
    }
    const frame = Array.from(drawing.children).find(
      (e) => all(e, "cNvPr")[0]?.getAttribute("name") === op.name && all(e, "chart").length
    );
    if (existing && !frame) throw new Error("Unsupported chart placement.");
    const previous = frame && parts.resolve(drawingPath, all(frame, "chart")[0]);
    if (op.action === "remove") {
      frame!.remove();
      previous!.link.remove();
      parts.removePart(previous!.path);
      return;
    }
    const series: ChartSeriesInput[] = [];
    if (op.range) {
      const { start, end } = rect(op.range);
      if (start.row === end.row || start.col === end.col || end.col - start.col > 255)
        throw new Error("Include a header row, categories and 1–255 value columns.");
      const source = op.sourceSheet ?? op.sheet;
      if (!book.sheetNames.includes(source)) throw new Error("Missing chart source worksheet.");
      const data = book.getSheetByName(source);
      try {
        function reference(col: number) {
          const abs = (row: number) => a1({ row, col }).replace(/^([A-Z]+)(\d+)$/, "$$$1$$$2");
          return {
            refType: "formula" as const,
            formula: quote(source) + abs(start.row + 1) + ":" + abs(end.row),
          };
        }
        for (let col = start.col + 1; col <= end.col; col++)
          series.push({
            name: data.getFormattedValueAt(start.row, col) ?? "",
            categories: reference(start.col),
            values: reference(col),
          });
      } finally {
        data.free();
      }
    } else if (existing)
      for (const s of existing.chart.series)
        series.push({ name: s.name, values: s.values, categories: s.categories });
    const types = {
      column: "ColumnClustered",
      line: "Line",
      bar: "BarClustered",
      area: "Area",
      pie: "Pie",
      doughnut: "Doughnut",
    };
    const from = op.destination ? address(op.destination) : undefined;
    const anchor = from
      ? { type: "twoCell" as const, from, to: checked({ row: from.row + 15, col: from.col + 8 }) }
      : existing?.anchor;
    if (!anchor) throw new Error("Specify chart placement.");
    output.addDrawing({
      kind: "chart",
      name: op.name,
      anchor,
      chart: {
        chartType: op.chartType ? types[op.chartType] : existing!.chart.chartType,
        title: op.title ?? existing?.chart.title,
        series,
      },
    });
    const generated = new Parts(unzipSync(scratch.saveXlsxBytes()));
    const template = generated.get("xl/drawings/drawing1.xml").firstElementChild!;
    const newFrame = drawing.ownerDocument.importNode(template, true) as Element;
    const id = frame
      ? Number(all(frame, "cNvPr")[0].getAttribute("id"))
      : all(drawing, "cNvPr").reduce((max, e) => Math.max(max, Number(e.getAttribute("id"))), 0) + 1;
    attrs(all(newFrame, "cNvPr")[0], { id, name: op.name });
    const target = previous?.path ?? parts.fresh("xl/charts/chart");
    const rid = previous?.link.getAttribute("Id") ?? parts.link(drawingPath, target, "chart");
    attrs(all(newFrame, "chart")[0], { "r:id": rid });
    drawing.insertBefore(newFrame, frame ?? null);
    frame?.remove();
    parts.files[target] = generated.files["xl/charts/chart1.xml"];
    if (!previous) parts.register(target, "drawingml.chart");
  } finally {
    sheet.free();
    output.free();
    scratch.free();
  }
}
