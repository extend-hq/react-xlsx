import { operationName } from "./ops.ts";
import assert from "node:assert/strict";
import test from "node:test";
import { readFileSync } from "node:fs";
import { unzipSync, zipSync, strToU8, strFromU8 } from "fflate";
import { Workbook, initSync, parseXmlTree } from "../duke-sheets/generated/duke_sheets_wasm.js";
import { configureWorkbookXmlDecoder } from "../workbook-xml.ts";
import { saveCellChanges } from "../cell-package.ts";
import { createXlsxMemoryStore } from "./memory.ts";
import { applyWorkbookCommands } from "./package/index.ts";
import { createXlsxAgent, type XlsxWorkbookCommand } from "./index.ts";
import { inspectWorkbook } from "./inspect.ts";
import { Parts, child, children, wbPath } from "./package/xml.ts";

initSync({
  module: readFileSync(new URL("../duke-sheets/generated/duke_sheets_wasm_bg.wasm", import.meta.url)),
});
configureWorkbookXmlDecoder(parseXmlTree);
const sheet = "Sheet1";
const retained = strToU8('<extra xmlns="urn:other"/>');
function fixture() {
  const book = new Workbook();
  const ws = book.getSheet(0);
  ["Group", "Red", "Blue", "Red"].forEach((value, row) => {
    ws.setCell("A" + (row + 1), value);
    ws.setCell("B" + (row + 1), row || "Amount");
  });
  ws.setFormula("D2", "=B2+$B$2");
  book.calculate();
  const files = unzipSync(book.saveXlsxBytes());
  files["customXml/item1.xml"] = retained;
  const input = zipSync(files);
  ws.free();
  book.free();
  const store = createXlsxMemoryStore(
    Workbook.fromBytes(input),
    {},
    (current, changes, base) =>
      saveCellChanges(current, base ?? input, changes, (archive) => {
        const parts = new Parts(archive);
        return children(child(parts.get(wbPath), "sheets")!, "sheet").map((e) => ({
          name: e.getAttribute("name")!,
          path: parts.resolve(wbPath, e).path,
        }));
      }),
    applyWorkbookCommands
  );
  return { store, input };
}

type Verify = (info: ReturnType<typeof inspectWorkbook>, book: Workbook) => void;
const range = { kind: "xlsx_range", sheet } as const;
const style = { kind: "xlsx_format", sheet } as const;
const layout = { kind: "xlsx_structure", sheet } as const;
const other = { kind: "xlsx_sheet", sheet: "Report", action: "create" } as const;
const table = { kind: "xlsx_table", sheet, name: "Items" } as const;
const chart = { kind: "xlsx_chart", sheet, name: "Trend" } as const;
const pivot = { kind: "xlsx_pivot", sheet, name: "Summary" } as const;
const list = { kind: "xlsx_validate", sheet, range: "A2:A4" } as const;
const createTable = { ...table, action: "create", range: "A1:B4" } as const;
const createChart = {
  ...chart,
  action: "create",
  range: "A1:B4",
  chartType: "column",
  title: "Results",
  destination: "H1",
} as const;
const createPivot = {
  ...pivot,
  action: "create",
  range: "A1:B4",
  rows: ["Group"],
  valueField: "Amount",
  destination: "G1",
} as const;
const dropdown = { ...list, action: "list", values: ["Red", "Blue"] } as const;
function cell(book: Workbook, addr: string, name = sheet) {
  const ws = book.getSheetByName(name);
  try {
    return ws.getFormattedValue(addr) ?? "";
  } finally {
    ws.free();
  }
}
const cases: [XlsxWorkbookCommand[], Verify][] = [
  [
    [{ ...range, action: "copy", range: "A2:B3", destination: "E1" }],
    (_, wb) => assert.equal(cell(wb, "F2"), "2"),
  ],
  [
    [{ ...range, action: "move", range: "B2:B4", destination: "F2" }],
    (_, wb) => {
      assert.equal(cell(wb, "B2"), "");
      assert.equal(cell(wb, "F3"), "2");
      assert.equal(cell(wb, "D2"), "2");
    },
  ],
  [
    [{ ...range, action: "autofill", range: "D2", target: "D2:D4" }],
    (_, wb) => assert.equal(cell(wb, "D4"), "4"),
  ],
  [[{ ...range, action: "clear", range: "B2:B4" }], (_, wb) => assert.equal(cell(wb, "B2"), "")],
  [[{ ...range, action: "uppercase", range: "A2:A4" }], (_, wb) => assert.equal(cell(wb, "A3"), "BLUE")],
  [
    [{ ...range, action: "replace", range: "A2:A4", find: "Red", replacement: "Green" }],
    (_, wb) => assert.equal(cell(wb, "A4"), "Green"),
  ],
  [
    [
      {
        ...style,
        action: "style",
        range: "A1:B2",
        bold: true,
        font: "Arial",
        italic: true,
        align: "center",
        wrap: true,
        fill: "AABBCC",
        border: "thin",
        numberFormat: "0.00",
      },
    ],
    (i, wb) => {
      const s = i.details[0].style;
      assert(s.font.bold && s.font.italic && s.alignment.wrapText);
      assert.equal(s.border.left.style, "thin");
      assert.equal(s.alignment.horizontal, "center");
      assert.equal(s.fill.color.hex, "FFAABBCC");
      assert.equal(cell(wb, "B2"), "1.00");
    },
  ],
  [
    [
      {
        ...style,
        action: "conditional",
        range: "B2:B4",
        operator: "greaterThan",
        value: "1",
        fill: "FFCCCC",
      },
    ],
    (i) => assert.equal(i.conditionalFormats[0].formula1, "1"),
  ],
  [
    [{ ...layout, action: "insertRows", range: "A2" }],
    (_, wb) => {
      assert.equal(cell(wb, "B3"), "1");
      assert.equal(cell(wb, "D3"), "2");
    },
  ],
  [[{ ...layout, action: "deleteRows", range: "A2" }], (_, wb) => assert.equal(cell(wb, "A2"), "Blue")],
  [[{ ...layout, action: "insertColumns", range: "B1" }], (_, wb) => assert.equal(cell(wb, "C1"), "Amount")],
  [[{ ...layout, action: "deleteColumns", range: "A1" }], (_, wb) => assert.equal(cell(wb, "A1"), "Amount")],
  [
    [{ ...layout, action: "columnWidth", size: 23, range: "A1" }],
    (i) => assert.equal(i.details[0].columnWidth, 23),
  ],
  [
    [{ ...layout, action: "rowHeight", size: 30, range: "A1" }],
    (i) => assert.equal(i.details[0].rowHeight, 30),
  ],
  [[{ ...layout, action: "merge", range: "F2:G2" }], (i) => assert.equal(i.merges[0].range, "F2:G2")],
  [
    [
      { ...layout, action: "merge", range: "F2:G2" },
      { ...layout, action: "unmerge", range: "F2:G2" },
    ],
    (i) => assert.equal(i.merges.length, 0),
  ],
  [[{ ...layout, action: "freeze", range: "B2" }], (i) => assert.deepEqual(i.freeze, { row: 1, col: 1 })],
  [[other], (i) => assert.deepEqual(i.sheets, [sheet, "Report"])],
  [
    [other, { ...other, action: "rename", newName: "Totals" }],
    (i) => assert.deepEqual(i.sheets, [sheet, "Totals"]),
  ],
  [[other, { ...other, action: "delete" }], (i) => assert.deepEqual(i.sheets, [sheet])],
  [[createTable], (i) => assert.equal(i.tables[0].reference, "A1:B4")],
  [
    [createTable, { ...table, action: "sort", column: "Amount", order: "descending" }],
    (_, wb) => {
      assert.equal(cell(wb, "B2"), "3");
      assert.equal(cell(wb, "B4"), "1");
    },
  ],
  [
    [createTable, { ...table, action: "filter", column: "Group", values: ["Red"] }],
    (i) => assert.equal(i.details.find((c) => c.address === "A3")!.hiddenRow, true),
  ],
  [[createTable, { ...table, action: "remove" }], (i) => assert.equal(i.tables.length, 0)],
  [[createChart], (i) => assert.equal(i.charts[0].title, "Results")],
  [
    [createChart, { ...chart, action: "update", title: "Updated", chartType: "line" }],
    (i) => {
      assert.equal(i.charts[0].title, "Updated");
      assert.equal(i.charts[0].type, "Line");
    },
  ],
  [[createChart, { ...chart, action: "remove" }], (i) => assert.equal(i.charts.length, 0)],
  [
    [createPivot],
    (i, wb) => {
      assert.equal(i.pivots[0].outputRange, "G1:H4");
      assert.equal(cell(wb, "H4"), "6");
    },
  ],
  [
    [createPivot, { ...pivot, action: "update", aggregation: "average" }, { ...pivot, action: "refresh" }],
    (_, wb) => assert.equal(cell(wb, "H4"), "2"),
  ],
  [
    [createPivot, { ...pivot, action: "remove" }],
    (i, wb) => {
      assert.equal(i.pivots.length, 0);
      assert.equal(cell(wb, "H4"), "");
    },
  ],
  [[dropdown], (i) => assert.equal(i.validations[0].listSource, "Red,Blue")],
  [
    [{ ...list, action: "whole", operator: "between", formula: "1", formula2: "9" }],
    (i) => assert.equal(i.validations.length, 1),
  ],
  [[dropdown, { ...list, action: "clear" }], (i) => assert.equal(i.validations.length, 0)],
  [[{ ...range, action: "lowercase", range: "A2:A4" }], (_, book) => assert.equal(cell(book, "A2"), "red")],
  [
    [
      { ...range, action: "replace", range: "A2", find: "Red", replacement: "  Red  " },
      { ...range, action: "trim", range: "A2" },
    ],
    (_, book) => assert.equal(cell(book, "A2"), "Red"),
  ],
  [
    [
      { ...layout, action: "freeze", range: "A2" },
      { ...layout, action: "unfreeze", range: "A1" },
    ],
    (i) => assert.equal(i.freeze, null),
  ],
  [
    [
      createTable,
      { ...table, action: "filter", column: "Group", values: ["Red"] },
      { ...table, action: "clearFilter" },
    ],
    (i) => assert.equal(i.details.find((c) => c.address === "A3")!.hiddenRow, false),
  ],
  [
    [
      {
        ...style,
        action: "conditional",
        range: "B2:B4",
        fill: "FFCC00",
        operator: "greaterThan",
        value: "1",
      },
      { ...style, action: "clearConditional", range: "B2:B4" },
    ],
    (i) => assert.equal(i.conditionalFormats.length, 0),
  ],
];
function modelOp(command: XlsxWorkbookCommand) {
  const { kind, action, sheet, ...args } = command;
  const op = operationName(command);
  if (op === "formatRange" && "range" in args) {
    const { range, ...style } = args;
    return { op, sheet, range, style };
  }
  if (op === "unfreezePanes") return { op, sheet };
  if (op === "setValidation") return { op, sheet, validationType: action, ...args };
  return { op, sheet, ...args };
}
for (const [ops, verify] of cases)
  test(
    ops.map((op) => op.kind + " " + op.action).join(" then ") +
      " supports review, discard, undo, redo and reopen",
    async (t) => {
      const { store, input } = fixture();
      t.after(() => store.dispose());
      async function stage() {
        const a = createXlsxAgent(store, { edits: "propose", turnId: "turn" });
        const result = await a.callTool("xlsx_edit", { ops: ops.map(modelOp) });
        assert.equal(result.structuredContent?.status, "proposed", result.content[0].text);
        assert.deepEqual(result.structuredContent.refused, []);
        assert.equal(result.structuredContent.applied, 0);
        assert.equal(result.structuredContent.proposed, ops.length);
        assert.equal((await a.session.inspect!()).view, "proposed");
        return a.getProposal()!;
      }
      (await stage()).discard();
      assert.deepEqual(await store.getXlsxBytes(), input);
      const proposal = await stage();
      assert.deepEqual(await store.getXlsxBytes(), input);
      await proposal.accept();
      const bytes = await store.getXlsxBytes();
      assert.deepEqual(unzipSync(bytes)["customXml/item1.xml"], retained);
      const xml = strFromU8(unzipSync(bytes)["xl/worksheets/sheet1.xml"]);
      assert(!xml.includes('xmlns=""'));
      const reopened = Workbook.fromBytes(bytes);
      try {
        verify(inspectWorkbook(reopened, sheet, "A1:D4"), reopened);
      } finally {
        reopened.free();
      }
      store.undo();
      assert.deepEqual(await store.getXlsxBytes(), input);
      store.redo();
      assert.deepEqual(await store.getXlsxBytes(), bytes);
    }
  );
for (const op of ["setFill", "formatRange"] as const) {
  test(`${op} clears only direct fills through review, save, undo and redo`, async (t) => {
    const { store } = fixture();
    t.after(() => store.dispose());
    const range = "B2:B4";
    const seed = await createXlsxAgent(store).session.apply([
      { op: "formatRange", sheet, range, style: { fill: "FFFF00", bold: true, numberFormat: "0.00" } },
      { op: "setFill", sheet, address: "B3", fill: "00CC22" },
      { op: "addConditionalFormat", sheet, range, operator: "greaterThan", value: "1", fill: "FFCCCC" },
    ]);
    assert.deepEqual(seed.refused, []);
    const before = await store.getXlsxBytes();
    const a = createXlsxAgent(store, { edits: "propose" });
    const clear = op === "setFill" ? { address: "B3", fill: "none" } : { range, style: { fill: "none" } };
    const report = await a.callTool("xlsx_edit", { ops: [{ op, sheet, ...clear }] });
    assert.equal(report.structuredContent?.proposed, 1, report.content[0].text);
    const committed = await a.session.read({ sheet, range, view: "committed" });
    const pending = await a.session.read({ sheet, range });
    assert.equal(pending.view, "proposed");
    assert.deepEqual(
      committed.cells.map((c) => c.fill),
      ["FFFF00", "00CC22", "FFFF00"]
    );
    const expected = op === "setFill" ? ["FFFF00", undefined, "FFFF00"] : [undefined, undefined, undefined];
    assert.deepEqual(
      pending.cells.map((c) => c.fill),
      expected
    );
    const inspection = await a.session.inspect!(sheet, range);
    assert.equal(inspection.view, "proposed");
    const { details } = inspection;
    assert(details);
    assert.deepEqual(
      details.map((d) => d.style.fill.color?.hex?.slice(-6)),
      expected
    );
    assert.deepEqual(await store.getXlsxBytes(), before);
    await a.getProposal()!.accept();
    const bytes = await store.getXlsxBytes();
    assert.deepEqual(unzipSync(bytes)["customXml/item1.xml"], retained);
    const reopened = Workbook.fromBytes(bytes);
    t.after(() => reopened.free());
    const info = inspectWorkbook(reopened, sheet, range);
    assert.equal(info.conditionalFormats[0].formula1, "1");
    assert(info.details.every((d) => d.style.font.bold));
    assert.deepEqual(
      info.details.map((d) => d.value),
      ["1.00", "2.00", "3.00"]
    );
    assert.deepEqual(
      info.details.map((d) => d.style.fill.color?.hex?.slice(-6)),
      expected
    );
    assert.equal(cell(reopened, "D2"), "2");
    store.undo();
    assert.deepEqual(await store.getXlsxBytes(), before);
    store.redo();
    assert.deepEqual(await store.getXlsxBytes(), bytes);
  });
}

test("removing the only style on a cell survives reopening", async (t) => {
  const { store } = fixture();
  t.after(() => store.dispose());
  const a = createXlsxAgent(store);
  await a.session.apply([{ op: "formatRange", sheet, range: "A1", style: { fill: "ABCDEF" } }]);
  assert.equal((await a.session.read({ range: "A1" })).cells[0].fill, "ABCDEF");
  await a.session.apply([{ op: "setFill", sheet, address: "A1", fill: "none" }]);
  const reopened = createXlsxMemoryStore(Workbook.fromBytes(await store.getXlsxBytes()));
  t.after(() => reopened.dispose());
  const { cells } = await createXlsxAgent(reopened).session.read({ range: "A1" });
  assert.equal(cells[0].value, "Group");
  assert.equal(cells[0].fill, undefined);
});

test("none cannot replace a required font or conditional color", async (t) => {
  const { store, input } = fixture();
  t.after(() => store.dispose());
  const range = "B2:B4";
  const report = await createXlsxAgent(store).session.apply([
    { op: "formatRange", sheet, range, style: { color: "none" } },
    { op: "addConditionalFormat", sheet, range, operator: "greaterThan", value: "1", fill: "none" },
  ]);
  assert.equal(report.refused.length, 2);
  assert.deepEqual(await store.getXlsxBytes(), input);
});

test("inspect exposes formula dependencies without write access", async (t) => {
  const { store, input } = fixture();
  t.after(() => store.dispose());
  const a = createXlsxAgent(store, { readOnly: true });
  const header = await a.callTool("xlsx_inspect", { range: "A1" });
  assert.equal(header.structuredContent?.used, "A1:D4");
  assert.equal((header.structuredContent?.details as { value: string }[])[0].value, "Group");
  const info = await a.callTool("xlsx_inspect", { range: "D2" });
  assert.deepEqual((info.structuredContent?.details as { references: unknown[] }[])[0].references[0], {
    sheet,
    range: "B2:B2",
  });
  assert((await a.callTool("xlsx_edit", { ops: [modelOp(createChart)] })).isError);
  assert.deepEqual(await store.getXlsxBytes(), input);
});
test("mixed cross-sheet changes are atomic, reject missing prerequisites and support later cell edits", async (t) => {
  const { store, input } = fixture();
  t.after(() => store.dispose());
  const a = createXlsxAgent(store, { edits: "propose" });
  await a.session.command(other);
  await a.session.edit("Report", [{ address: "A1", kind: "formula", text: "=SUM(Sheet1!B2:B4)" }]);
  await a.session.command({ ...createChart, sheet: "Report", sourceSheet: sheet });
  const p = a.getProposal()!;
  await assert.rejects(async () => p.accept({ only: [1, 2] }));
  assert.deepEqual(await store.getXlsxBytes(), input);
  await p.accept();
  assert.equal((await a.session.read({ range: "Report!A1" })).cells[0].value, "6");
  const b = createXlsxAgent(store);
  await b.session.edit(sheet, [{ address: "B2", kind: "value", text: "5" }]);
  const wb = Workbook.fromBytes(await store.getXlsxBytes());
  try {
    assert.equal(cell(wb, "A1", "Report"), "10");
    assert.equal(inspectWorkbook(wb, "Report").charts.length, 1);
  } finally {
    wb.free();
  }
  store.undo();
  store.undo();
  assert.deepEqual(await store.getXlsxBytes(), input);
});
test("command policy, cell-only actions, cancellation and stale proposals prevent writes", async (t) => {
  const { store, input } = fixture();
  t.after(() => store.dispose());
  for (const opts of [{ allowEdit: () => true }, { allowCommand: () => false }]) {
    const agent = createXlsxAgent(store, opts);
    assert((await agent.callTool("xlsx_edit", { ops: [{ op: "createSheet", sheet: "New" }] })).isError);
  }
  const signal = new AbortController();
  const a = createXlsxAgent(store, { edits: "propose", signal: signal.signal });
  await a.session.command(other);
  signal.abort();
  assert.throws(() => a.getProposal()!.accept());
  const b = createXlsxAgent(store, { edits: "propose" });
  await b.session.command(other);
  await createXlsxAgent(store).session.command(dropdown);
  assert.throws(() => b.getProposal()!.accept());
  store.undo();
  assert.deepEqual(await store.getXlsxBytes(), input);
});
test("consecutive retries do not duplicate structural proposals", async (t) => {
  const { store, input } = fixture();
  t.after(() => store.dispose());
  const a = createXlsxAgent(store, { edits: "propose" });
  await a.session.command(other);
  await a.session.command(other);
  assert.equal(a.getProposal()?.edits.length, 1);
  await a.getProposal()?.accept();
  assert.deepEqual(
    store.getState().sheets.map((s) => s.name),
    [sheet, other.sheet]
  );
  store.undo();
  assert.deepEqual(await store.getXlsxBytes(), input);
});

test("deleting a range endpoint shrinks formula ranges and preserves whole columns", async (t) => {
  const { store } = fixture();
  t.after(() => store.dispose());
  const a = createXlsxAgent(store);
  await a.session.edit(sheet, [
    { address: "F1", kind: "formula", text: "=SUM(B2:B4)" },
    { address: "G1", kind: "formula", text: "=SUM(B:B)" },
  ]);
  await a.session.command({ ...layout, action: "deleteRows", range: "A2" });
  const cells = (await a.session.read({ range: "F1:G1" })).cells;
  assert.match(cells[0].formula, /SUM\(B2:B3\)/);
  assert.match(cells[1].formula, /SUM\(B:B\)/);
  assert.equal(cells[0].value, "5");
});
test("renaming the active worksheet retargets formulas and preserves session history", async (t) => {
  const { store } = fixture();
  t.after(() => store.dispose());
  const a = createXlsxAgent(store);
  await a.session.command(other);
  await a.session.edit("Report", [{ address: "A1", kind: "formula", text: "=Sheet1!B2" }]);
  await a.session.command({ kind: "xlsx_sheet", action: "rename", sheet, newName: "New Data" });
  const cell = (await a.session.read({ range: "Report!A1" })).cells[0];
  assert.match(cell.formula, /'New Data'!B2/);
  assert.equal(cell.value, "1");
  a.session.undo!();
  assert.equal(store.getState().activeSheet, sheet);
  a.session.redo!();
  assert.equal(store.getState().activeSheet, "New Data");
});

test("shifting rows on a different sheet preserves cached values of unrelated volatile formulas", () => {
  const book = new Workbook();
  const ws = book.getSheet(0);
  ws.setFormula("A1", "=TODAY()");
  book.addSheet("Other");
  book.calculate();
  const parts = unzipSync(book.saveXlsxBytes());
  ws.free();
  book.free();
  const path = "xl/worksheets/sheet1.xml";
  parts[path] = strToU8(strFromU8(parts[path]).replace(/<v>[^<]*<\/v>/, "<v>30000</v>"));
  assert.match(strFromU8(parts[path]), /<v>30000<\/v>/);
  const output = applyWorkbookCommands(Workbook, zipSync(parts), [
    { kind: "xlsx_structure", sheet: "Other", action: "insertRows", range: "A1" },
  ]);
  assert.deepEqual(unzipSync(output)[path], parts[path]);
});

test("the model gets only permitted operations and fields, and typed calls enforce the same policy", async (t) => {
  const { store, input } = fixture();
  t.after(() => store.dispose());
  const a = createXlsxAgent(store, { operations: ["setFormula"] });
  assert.deepEqual(a.tools.map((t) => t.name).sort(), [
    "xlsx_edit",
    "xlsx_find",
    "xlsx_inspect",
    "xlsx_read",
  ]);
  const tool = a.tools.find((t) => t.name === "xlsx_edit")!;
  const fields = tool.inputSchema.properties!.ops.items!.properties!;
  assert.deepEqual(Object.keys(fields).sort(), ["address", "formula", "op", "sheet"]);
  assert.deepEqual(fields.op.enum, ["setFormula"]);
  assert.doesNotMatch(tool.description, /createSheet|setFill/);
  assert.throws(() => a.session.command(other), /disabled/);
  assert.throws(() => a.session.edit(sheet, [{ kind: "value", address: "B2", text: "9" }]), /disabled/);
  assert(
    (await a.callTool("xlsx_edit", { ops: [{ op: "setValue", sheet, address: "B2", value: "10" }] })).isError
  );
  assert(!createXlsxAgent(store, { operations: [] }).tools.some((t) => t.name === "xlsx_edit"));
  assert.deepEqual(await store.getXlsxBytes(), input);
});

test("mixed proposals read selected calculated values, styles and objects across calls and follow-up turns", async (t) => {
  const { store, input } = fixture();
  t.after(() => store.dispose());
  let notifications = 0;
  const a = createXlsxAgent(store, { edits: "propose", onProposal: () => notifications++ });
  const target = "Totals";
  const first = await a.session.apply([
    { op: "createSheet", sheet: target },
    { op: "setValue", sheet: target, address: "A1", value: "Total" },
    { op: "setFormula", sheet: target, address: "B1", formula: "=SUM(Sheet1!B2:B4)" },
    { op: "formatRange", sheet: target, range: "A1:B1", style: { bold: true } },
  ]);
  assert.equal(first.proposed, 4);
  assert.equal(first.results[2].after?.value, "6");
  const second = await a.session.apply([{ op: "setValue", sheet, address: "B2", value: "5" }]);
  assert.equal(notifications, 2);
  assert.equal(second.results[0].before?.value, "1");
  assert.equal(second.results[0].after?.value, "5");
  const p = a.getProposal()!;
  const b = createXlsxAgent(store, { previewProposal: p, readOnly: true });
  for (const agent of [a, b]) {
    const result = await agent.session.find({ sheet: target, query: "sum" });
    assert.equal(result.view, "proposed");
    assert.equal(result.cells[0].value, "10");
    assert.equal((await agent.session.read({ range: "B2", view: "committed" })).cells[0].value, "1");
    const info = await agent.callTool("xlsx_inspect", { sheet: target, range: "B1" });
    assert.equal(info.structuredContent?.view, "proposed");
    assert((info.structuredContent?.details as { style: { font: { bold: boolean } } }[])[0].style.font.bold);
  }
  p.setSelected(4, false);
  assert.equal((await b.session.read({ sheet: target, range: "B1" })).cells[0].value, "6");
  assert.deepEqual(await store.getXlsxBytes(), input);
  assert.throws(() => p.accept({ only: [2] }), /required/);
  await p.accept();
  const bytes = await store.getXlsxBytes();
  assert.deepEqual(unzipSync(bytes)["customXml/item1.xml"], retained);
  assert.equal((await a.session.read({ sheet: target })).view, "committed");
  await assert.rejects(a.session.read({ view: "proposed" }));
  const book = Workbook.fromBytes(bytes);
  try {
    assert.equal(cell(book, "B1", target), "6");
  } finally {
    book.free();
  }
  store.undo();
  assert.deepEqual(await store.getXlsxBytes(), input);
  store.redo();
  assert.deepEqual(await store.getXlsxBytes(), bytes);
});

test("failed prerequisites cannot redirect edits to an existing sheet and independent edits still succeed", async (t) => {
  const { store, input } = fixture();
  t.after(() => store.dispose());
  const agent = createXlsxAgent(store);
  const report = await agent.session.apply([
    { op: "createSheet", sheet: "Other" },
    { op: "createSheet", sheet },
    { op: "setValue", sheet, address: "A1", value: "Wrong" },
    { op: "setFormula", sheet: "Other", address: "B2", formula: "=Sheet1!B2*2" },
    { op: "setValue", sheet: "Other", address: "A1", value: "OK" },
    { op: "setFormula", sheet: "Other", address: "XFE1", formula: "=1" },
  ]);
  assert.deepEqual(
    report.refused.map((r) => r.index),
    [1, 2, 3, 5]
  );
  assert.deepEqual(
    report.results.map((r) => r.index),
    [0, 4]
  );
  assert.equal(report.applied, 2);
  assert.equal((await agent.session.read({ sheet: "Other", range: "A1" })).cells[0].value, "OK");
  assert.equal((await agent.session.read({ sheet, range: "A1" })).cells[0].value, "Group");
  store.undo();
  assert.deepEqual(await store.getXlsxBytes(), input);
});

test("streamed text waits for complete targets and cannot commit, including on cancellation or retry", async (t) => {
  const { store, input } = fixture();
  t.after(() => store.dispose());
  const a = createXlsxAgent(store, {
    operations: ["setValue"],
    edits: "propose",
    allowEdit: (_, op) => op.cell.col === 0,
  });
  const live = a.stream;
  let id = "partial";
  const args = { ops: [{ op: "setValue", sheet, address: "A12", value: "ab✶" }] };
  live.handle({ type: "tool-start", name: "xlsx_edit", id });
  live.handle({
    type: "tool-input-delta",
    id,
    delta: '{"ops":[{"op":"setValue","sheet":"Sheet1","value":"ab","address":"A1',
  });
  live.flush();
  assert.equal(live.getWriting().length, 0);
  live.handle({ type: "tool-abandoned", id });
  assert.equal((await a.callTool("xlsx_edit", args, id)).isError, true);
  assert.equal(a.getProposal(), undefined);
  id = "unicode";
  live.handle({ type: "tool-start", name: "xlsx_edit", id });
  live.handle({ type: "tool-input-delta", id, delta: JSON.stringify(args).split("✶")[0] + "\\u27" });
  live.flush();
  assert.equal(live.getWriting()[0].after, "ab");
  live.handle({ type: "tool-input-delta", id, delta: '36"}]}' });
  live.flush();
  assert.equal(live.getWriting()[0].after, "ab✶");
  assert.equal(a.getProposal(), undefined);
  live.handle({ type: "tool-abandoned", id });
  assert.equal(live.getWriting().length, 0);
  id = "denied";
  live.handle({ type: "tool-start", name: "xlsx_edit", id });
  live.handle({ type: "tool-input", id, input: { ops: [{ ...args.ops[0], address: "B3" }] } });
  assert.equal(live.getWriting().length, 0);
  id = "complete";
  const [r, again, read] = await Promise.all([
    a.callTool("xlsx_edit", args, id),
    a.callTool("xlsx_edit", args, id),
    a.callTool("xlsx_read", { range: "A12" }),
  ]);
  assert.deepEqual(again, r);
  assert.equal(read.structuredContent?.view, "proposed");
  assert.equal(a.getProposal()?.edits.length, 1);
  a.getProposal()!.discard();
  live.settle();
  assert.equal((await a.callTool("xlsx_edit", args, "late")).isError, true);
  assert.equal(a.getProposal(), undefined);
  assert.deepEqual(await store.getXlsxBytes(), input);
});

test("invalid merged cells are refused separately and a stopped preview cannot publish a proposal", async (t) => {
  const { store } = fixture();
  t.after(() => store.dispose());
  const a = createXlsxAgent(store);
  await a.session.apply([{ op: "mergeCells", sheet, range: "E1:F1" }]);
  const before = await store.getXlsxBytes();
  const report = await a.session.apply(
    ["B3", "F1", "B4"].map((address) => ({ op: "setValue", sheet, address, value: "7" }))
  );
  assert.equal(report.applied, 2);
  assert.deepEqual(
    report.refused.map((r) => r.index),
    [1]
  );
  store.undo();
  assert.deepEqual(await store.getXlsxBytes(), before);
  const controller = new AbortController();
  const b = createXlsxAgent(store, { edits: "propose", signal: controller.signal });
  const committing = b.session.apply([{ op: "setValue", sheet, address: "B2", value: "8" }]);
  controller.abort();
  await assert.rejects(committing);
  assert.equal(b.getProposal(), undefined);
  assert.deepEqual(await store.getXlsxBytes(), before);
});

test("cell formats in an ordered batch survive proposal review, undo, redo and reload", async (t) => {
  const { store, input } = fixture();
  t.after(() => store.dispose());
  const a = createXlsxAgent(store, { edits: "propose" });
  const args = {
    ops: [
      { op: "setValue", sheet, address: "E2", value: "12", formula: null },
      { op: "setFormula", sheet, address: "F2", formula: "=E2*2" },
      { op: "setFill", sheet, address: "F2", fill: "FF0033" },
      { op: "setNumberFormat", sheet, address: "F2", numberFormat: "0.00" },
    ],
  };
  const result = await a.callTool("xlsx_edit", args);
  assert.equal(result.structuredContent?.proposed, 4);
  const expected = (await a.session.read({ range: "F2" })).cells[0];
  assert.equal(expected.value, "24.00");
  assert.equal(expected.fill, "FF0033");
  assert.deepEqual(await store.getXlsxBytes(), input);
  await a.getProposal()!.accept();
  const bytes = await store.getXlsxBytes();
  const reopened = createXlsxMemoryStore(Workbook.fromBytes(bytes));
  t.after(() => reopened.dispose());
  assert.deepEqual((await createXlsxAgent(reopened).session.read({ range: "F2" })).cells[0], expected);
  store.undo();
  assert.deepEqual(await store.getXlsxBytes(), input);
  store.redo();
  assert.deepEqual(await store.getXlsxBytes(), bytes);
});

test("a new turn cannot read an obsolete or unrelated proposal as current", async (t) => {
  const { store } = fixture();
  const other = fixture().store;
  t.after(() => {
    store.dispose();
    other.dispose();
  });
  const a = createXlsxAgent(store, { edits: "propose" });
  await a.session.apply([{ op: "setValue", sheet, address: "A2", value: "Old" }]);
  const previewProposal = a.getProposal();
  await assert.rejects(createXlsxAgent(other, { previewProposal }).session.read({ view: "proposed" }));
  await createXlsxAgent(store).session.apply([{ op: "setValue", sheet, address: "A2", value: "New" }]);
  const next = createXlsxAgent(store, { previewProposal });
  const read = await next.session.read({ range: "A2" });
  assert.equal(read.view, "committed");
  assert.equal(read.cells[0].value, "New");
});

test("a harness can request a focused retry schema without changing permissions or the full tool list", async (t) => {
  const { store } = fixture();
  t.after(() => store.dispose());
  const a = createXlsxAgent(store, { operations: ["createChart", "setValue"] });
  const full = a.tools.find((tool) => tool.name === "xlsx_edit")!;
  const failed = await a.callTool("xlsx_edit", {
    ops: [{ op: "createChart", sheet, name: "Trend", range: "A1:B4" }],
  });
  const retry = a.toolsForRetry(failed).find((tool) => tool.name === "xlsx_edit")!;
  const schema = retry.inputSchema.properties!.ops.items!;
  assert.deepEqual(schema.properties!.op.enum, ["createChart"]);
  assert(schema.required!.includes("destination") && schema.required!.includes("chartType"));
  assert(!schema.properties!.value);
  const result = await retry.execute({ ops: [modelOp(createChart)] });
  assert.equal(result.structuredContent?.applied, 1);
  assert.equal(a.toolsForRetry(result), a.tools);
  assert(full.inputSchema.properties!.ops.items!.properties!.value);
  const disabled = await a.callTool("xlsx_edit", { ops: [{ op: "deleteSheet", sheet }] });
  assert.equal(a.toolsForRetry(disabled), a.tools);
});
for (const { rows, columns, ref, dataRow, dataCol, total } of [
  { rows: ["Group"], columns: [], ref: "G1:H4", dataRow: 1, dataCol: 1, total: "H4" },
  { rows: ["Group"], columns: ["Year"], ref: "G1:J5", dataRow: 2, dataCol: 1, total: "J5" },
  { rows: [], columns: ["Year"], ref: "G1:J3", dataRow: 2, dataCol: 1, total: "J3" },
  { rows: [], columns: [], ref: "G1:G2", dataRow: 1, dataCol: 0, total: "G2" },
]) {
  test(`pivot output and saved location agree after refresh at ${ref}`, async (t) => {
    const { store, input } = fixture();
    t.after(() => store.dispose());
    const agent = createXlsxAgent(store, { edits: "propose" });
    const result = await agent.callTool("xlsx_edit", {
      ops: [
        ...["Year", "2023", "2023", "2024"].map((value, i) => ({
          op: "setValue",
          sheet,
          address: "C" + (i + 1),
          value,
        })),
        { op: "setValue", sheet, address: "J6", value: "Retain" },
        {
          op: "createPivot",
          sheet,
          name: "Summary",
          range: "A1:C4",
          destination: "G1",
          valueField: "Amount",
          rows,
          columns,
        },
        { op: "refreshPivot", sheet, name: "Summary" },
      ],
    });
    assert.deepEqual(result.structuredContent?.refused, [], result.content[0].text);
    assert.equal((await agent.session.read({ sheet, range: total })).cells[0].value, "6");
    assert.deepEqual(await store.getXlsxBytes(), input);
    await agent.getProposal()!.accept();
    const bytes = await store.getXlsxBytes();
    const parts = new Parts(unzipSync(bytes));
    const location = child(parts.get("xl/pivotTables/pivotTable1.xml"), "location")!;
    assert.equal(location.getAttribute("ref"), ref);
    assert.equal(location.getAttribute("firstHeaderRow"), "1");
    assert.equal(location.getAttribute("firstDataRow"), String(dataRow));
    assert.equal(location.getAttribute("firstDataCol"), String(dataCol));
    const reopened = Workbook.fromBytes(bytes);
    try {
      assert.equal(inspectWorkbook(reopened, sheet, ref).pivots[0].outputRange, ref);
      assert.equal(cell(reopened, total), "6");
      assert.equal(cell(reopened, "J6"), "Retain");
      if (columns.length) {
        assert.equal(cell(reopened, "H1"), "Column Labels");
        const ws = reopened.getSheetByName(sheet);
        const year = ws.getCell("H2");
        try {
          assert.equal(year.asNumber(), 2023);
        } finally {
          year.free();
          ws.free();
        }
      }
      if (rows.length) assert.equal(cell(reopened, "G" + dataRow), "Row Labels");
      else assert.equal(cell(reopened, "G" + (columns.length ? 3 : 1)), "sum of Amount");
    } finally {
      reopened.free();
    }
    store.undo();
    assert.deepEqual(await store.getXlsxBytes(), input);
    store.redo();
    assert.deepEqual(await store.getXlsxBytes(), bytes);
  });
}

test("grouped pivot reserves its caption row before checking occupied cells", async (t) => {
  const { store, input } = fixture();
  t.after(() => store.dispose());
  const agent = createXlsxAgent(store, { edits: "propose" });
  const result = await agent.callTool("xlsx_edit", {
    ops: [
      { op: "setValue", sheet, address: "G3", value: "Retain" },
      {
        op: "createPivot",
        sheet,
        name: "Summary",
        range: "A1:B4",
        destination: "G1",
        valueField: "Amount",
        columns: ["Group"],
      },
    ],
  });
  assert.match(result.content[0].text, /would overwrite G3/);
  agent.getProposal()!.discard();
  assert.deepEqual(await store.getXlsxBytes(), input);
});
