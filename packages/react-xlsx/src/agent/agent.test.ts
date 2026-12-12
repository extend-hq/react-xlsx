import { readFileSync } from "node:fs";
import { createXlsxMemoryStore } from "./memory.ts";
import { initSync, Workbook } from "../duke-sheets/generated/duke_sheets_wasm.js";
import assert from "node:assert/strict";
import test from "node:test";
import {
  cellAddressToA1,
  createXlsxAgent,
  createXlsxSession,
  type XlsxCellEdit,
  type XlsxEditInput,
  type XlsxWorkbookStore,
} from "./index.ts";

function fixture() {
  const state = {
    identity: {},
    revision: 0,
    activeSheet: "Grid",
    selection: "Grid!B2",
    readOnly: false,
    sheets: [{ name: "Grid", used: { start: { row: 0, col: 0 }, end: { row: 255, col: 0 } } }],
  };
  const commits: Array<readonly XlsxCellEdit[]> = [];
  const store: XlsxWorkbookStore = {
    getState: () => ({ ...state }),
    async readCell(_, cell) {
      return { value: cell.row === 140 ? "Revenue" : "", formula: cell.row === 141 ? "SUM(A1:A2)" : "" };
    },
    apply(_, edits) {
      commits.push([...edits]);
      state.revision++;
    },
  };
  return { store, state, commits };
}

const edit = { sheet: "Grid", edits: [{ address: "B2", kind: "formula", text: "=SUM(A1:A2)" }] };

test("tool definitions and paginated reads work without a viewer or harness", async () => {
  const { store } = fixture();
  const agent = createXlsxAgent(store, { readOnly: true });
  assert.deepEqual(
    agent.listTools().tools.map((t) => t.name),
    ["xlsx_read", "xlsx_find"]
  );
  assert(agent.listTools().tools.every((t) => !("execute" in t)));
  const first = (await agent.callTool("xlsx_read", {})).structuredContent;
  assert.equal(first?.range, "A1:A256");
  assert.equal(first?.nextOffset, 128);
  assert.equal(first?.scanned, 128);
  const page = await agent.callTool("xlsx_read", { offset: 128 });
  assert.deepEqual(page.structuredContent?.cells, [
    { address: "A141", value: "Revenue", formula: "" },
    { address: "A142", value: "", formula: "SUM(A1:A2)" },
  ]);
  assert.deepEqual(
    (await createXlsxSession(store).find({ query: "sum" })).cells.map((c) => c.address),
    ["A142"]
  );
  assert.equal((await agent.callTool("xlsx_edit", edit)).isError, true);
});

test("a custom cell store can preview removing a fill without changing the committed cell", async () => {
  const { store, commits } = fixture();
  store.readCell = async () => ({ value: "1", formula: "", fill: "ABCDEF" });
  const agent = createXlsxAgent(store, { edits: "propose" });
  await agent.session.apply([{ op: "setFill", sheet: "Grid", address: "B2", fill: "none" }]);
  const pending = await agent.session.read({ range: "B2" });
  assert.equal(pending.view, "proposed");
  assert.equal(pending.cells[0].fill, undefined);
  assert.equal((await agent.session.read({ range: "B2", view: "committed" })).cells[0].fill, "ABCDEF");
  agent.getProposal()!.discard();
  assert.equal(commits.length, 0);
});

test("invalid and out-of-scope batches do not partially commit, and retries share the result", async () => {
  const { store, commits } = fixture();
  const agent = createXlsxAgent(store, { allowEdit: (_, edit) => cellAddressToA1(edit.cell) === "B2" });
  for (const address of ["XFE2", "Grid!B2", "B2:C2", "C2"]) {
    assert.equal(
      (await agent.callTool("xlsx_edit", { ...edit, edits: [...edit.edits, { ...edit.edits[0], address }] }))
        .isError,
      true
    );
  }
  assert.equal(commits.length, 0);
  const responses = await Promise.all([
    agent.callTool("xlsx_edit", edit, "id"),
    agent.tools[2].execute(edit, { toolCallId: "id" }),
  ]);
  assert.deepEqual(responses[0], responses[1]);
  assert.equal(commits.length, 1);
});

test("review accepts once as one batch or discards without writing", async () => {
  const { store, commits } = fixture();
  const agent = createXlsxAgent(store, { edits: "propose" });
  await agent.callTool("xlsx_edit", edit);
  agent.getProposal()!.discard();
  assert.equal(commits.length, 0);
  await agent.callTool("xlsx_edit", edit);
  await agent.callTool("xlsx_edit", { ...edit, edits: [{ address: "C3", kind: "fill", text: "A0FF00" }] });
  const proposal = agent.getProposal()!;
  assert.equal(proposal.edits.length, 2);
  proposal.accept();
  assert.throws(() => proposal.accept());
  assert.equal(commits.length, 1);
  assert.equal(commits[0].length, 2);
});

test("stale proposals, changed sheets, read-only switches and aborted turns cannot write", async () => {
  for (const change of ["revision", "identity", "sheet", "readOnly", "abort"]) {
    const { store, state, commits } = fixture();
    const abort = new AbortController();
    const agent = createXlsxAgent(store, { edits: "propose", signal: abort.signal });
    await agent.callTool("xlsx_edit", edit);
    if (change === "revision") state.revision++;
    if (change === "identity") state.identity = {};
    if (change === "sheet") state.activeSheet = "Other";
    if (change === "readOnly") state.readOnly = true;
    if (change === "abort") abort.abort();
    assert.throws(() => agent.getProposal()!.accept());
    assert.equal((await agent.callTool("xlsx_edit", edit)).isError, true);
    assert.equal(commits.length, 0);
  }
});

test("a review tracks replacements and applies only the selected properties once", async () => {
  const { store, commits } = fixture();
  store.inspectCell = () => ({ value: "4", formula: "2+2", fill: "123456" });
  let proposals = 0;
  const agent = createXlsxAgent(store, { edits: "propose", onProposal: () => proposals++ });
  await agent.callTool("xlsx_edit", edit);
  const proposal = agent.getProposal()!;
  let notifications = 0;
  const stop = proposal.subscribe(() => notifications++);
  const initial = proposal.getSnapshot();
  assert.equal(initial.edits[0].before, "=2+2");
  assert.equal(initial.edits[0].after, "=SUM(A1:A2)");
  proposal.setSelected(0, false);
  assert.throws(() => proposal.accept());
  await agent.callTool("xlsx_edit", {
    sheet: "Grid",
    edits: [
      { address: "B2", kind: "value", text: "20" },
      { address: "B2", kind: "fill", text: "005599" },
    ],
  });
  assert.equal(proposals, 1);
  assert.equal(proposal.edits.length, 2);
  assert.equal(proposal.getSnapshot().edits[0].after, "20");
  assert.deepEqual(proposal.getSnapshot().selected, [1]);
  assert.equal(proposal.getSnapshot().edits[1].before, "123456");
  assert.throws(() => proposal.accept({ only: [0, 9] }));
  assert.equal(commits.length, 0);
  proposal.accept();
  stop();
  assert.equal(notifications, 3);
  assert.equal(proposal.status, "accepted");
  assert.deepEqual(proposal.getSnapshot().acceptedIndices, [1]);
  assert.deepEqual(
    commits[0].map((e) => e.kind),
    ["fill"]
  );
  assert.equal(initial.status, "open");
  assert.equal(agent.getProposal(), undefined);
});

test("late, abandoned and externally completed calls cannot write cells", async () => {
  const { store, commits } = fixture();
  const agent = createXlsxAgent(store);
  const start = (id: string) => agent.stream.handle({ type: "tool-start", name: "xlsx_edit", id });
  start("late");
  agent.stream.handle({ type: "tool-abandoned", id: "late" });
  start("late");
  assert.equal((await agent.callTool("xlsx_edit", edit, "late")).isError, true);
  const queued = agent.callTool("xlsx_edit", edit, "queued");
  agent.stream.handle({ type: "tool-abandoned", id: "queued" });
  assert.equal((await queued).isError, true);
  const result = { content: [{ type: "text" as const, text: "Done" }] };
  agent.stream.handle({ type: "tool-result", id: "handled", result });
  assert.deepEqual(await agent.callTool("xlsx_edit", edit, "handled"), result);
  assert.equal(commits.length, 0);
  await agent.callTool("xlsx_edit", edit, "fresh");
  assert.equal(commits.length, 1);
});

test("empty and invalid review selections do not commit a partial edit", async () => {
  const { store, commits } = fixture();
  const agent = createXlsxAgent(store, { edits: "propose" });
  await agent.callTool("xlsx_edit", edit);
  const proposal = agent.getProposal()!;
  proposal.setSelected(0, false);
  assert.throws(() => proposal.accept(), /Select at least one/);
  for (const only of [[], [-1], [0, 1], [0.5]]) {
    assert.throws(() => proposal.accept({ only }));
  }
  assert.equal(proposal.status, "open");
  assert.equal(commits.length, 0);
  await proposal.accept({ only: [0, 0] });
  assert.deepEqual(proposal.getSnapshot().acceptedIndices, [0]);
  assert.equal(commits[0].length, 1);
});

test("discarded proposals stay closed and cannot change later reviews", async () => {
  const { store, commits } = fixture();
  const agent = createXlsxAgent(store, { edits: "propose" });
  await agent.callTool("xlsx_edit", edit);
  const first = agent.getProposal()!;
  first.discard();
  await agent.callTool("xlsx_edit", { sheet: "Grid", edits: [{ address: "C1", kind: "value", text: "2" }] });
  first.discard();
  assert.equal(first.getSnapshot().edits[0].label, "B2");
  assert.throws(() => first.setSelected(0, false));
  agent.getProposal()!.accept({ only: [0, 0] });
  assert.equal(commits[0].length, 1);
});

test("read-only navigation is scoped to the active sheet and cannot mutate history", async () => {
  const { store } = fixture();
  let target = "";
  store.reveal = (_, range) => {
    target = cellAddressToA1(range.start);
  };
  store.undo = () => assert.fail();
  const agent = createXlsxAgent(store, { readOnly: true });
  assert.throws(() => agent.session.undo!());
  assert.equal((await agent.callTool("xlsx_select", { range: "Other!A1" })).isError, true);
  await agent.callTool("xlsx_select", { range: "B4:C6" });
  assert.equal(target, "B4");
});

test("native edits, selection, grouped undo and redo survive export and reopen", async (t) => {
  initSync({
    module: readFileSync(new URL("../duke-sheets/generated/duke_sheets_wasm_bg.wasm", import.meta.url)),
  });
  const workbook = new Workbook();
  const name = workbook.sheetNames[0];
  const sheet = workbook.getSheet(0);
  sheet.setCell("B2", 10);
  sheet.mergeCells("D1:E1");
  sheet.free();
  const other = workbook.getSheet(workbook.addSheet("Other data"));
  other.setCell("C3", "Alpha");
  other.free();
  const store = createXlsxMemoryStore(workbook, { activeSheet: name });
  t.after(() => store.dispose());
  const agent = createXlsxAgent(store, { turnId: "one" });
  const revisions: number[] = [];
  const stop = agent.session.subscribe!(() => revisions.push(agent.session.getRevision()));
  assert.equal((await agent.session.read({ range: "'Other data'!C3" })).cells[0].value, "Alpha");
  assert.throws(() =>
    agent.session.edit(name, [
      { address: "B2", kind: "value", text: "0" },
      { address: "E1", kind: "value", text: "1" },
    ])
  );
  assert.equal((await agent.session.read()).cells[0].value, "10");
  await agent.callTool("xlsx_edit", { sheet: name, edits: [{ address: "B2", kind: "value", text: "16" }] });
  await agent.callTool("xlsx_edit", {
    sheet: name,
    edits: [
      { address: "B2", kind: "value", text: "18" },
      { address: "B3", kind: "formula", text: "=B2*2" },
      { address: "B3", kind: "numberFormat", text: "0.00" },
      { address: "B3", kind: "fill", text: "00CCEE" },
    ],
  });
  const cells = (await agent.session.read()).cells;
  assert.equal(cells[1].value, "36.00");
  assert.equal(cells[1].fill, "00CCEE");
  agent.session.undo!();
  assert.deepEqual(
    (await agent.session.read()).cells.map((c) => c.value),
    ["10"]
  );
  agent.session.redo!();
  stop();
  assert.deepEqual(revisions, [1, 2, 3, 4]);
  const reopened = createXlsxMemoryStore(Workbook.fromBytes(await store.getXlsxBytes()), {
    readOnly: true,
    activeSheet: name,
  });
  t.after(() => reopened.dispose());
  assert.deepEqual((await createXlsxSession(reopened).read()).cells, cells);
  assert.throws(() => createXlsxSession(reopened).edit(name, edit.edits as XlsxEditInput[]));
  store.setActiveSheet("Other data");
  assert.equal(createXlsxSession(store).assertCurrent().activeSheet, "Other data");
  store.dispose();
  assert.throws(() => store.getState());
});
