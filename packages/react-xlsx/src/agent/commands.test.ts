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
];
for (const [ops, verify] of cases)
  test(
    ops.map((op) => op.kind + " " + op.action).join(" then ") +
      " supports review, discard, undo, redo and reopen",
    async (t) => {
      const { store, input } = fixture();
      t.after(() => store.dispose());
      async function stage() {
        const a = createXlsxAgent(store, { edits: "propose", turnId: "turn" });
        for (const { kind, ...args } of ops) {
          const result = await a.callTool(kind, args);
          assert.equal(result.structuredContent?.status, "proposed", result.content[0].text);
          assert.equal(result.structuredContent.applied, 0);
        }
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
  assert((await a.callTool("xlsx_chart", createChart)).isError);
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
    assert((await agent.callTool("xlsx_sheet", { sheet: "New", action: "create" })).isError);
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
  await a.callTool("xlsx_sheet", { action: "create", sheet: other.sheet });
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
