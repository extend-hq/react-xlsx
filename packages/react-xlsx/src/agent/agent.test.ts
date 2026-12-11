import assert from "node:assert/strict";
import test from "node:test";
import {
  cellAddressToA1,
  createXlsxAgent,
  createXlsxSession,
  type XlsxCellEdit,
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
  assert.equal((await agent.callTool("xlsx_read", {})).structuredContent?.nextOffset, 128);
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
