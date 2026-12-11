import assert from "node:assert/strict";
import test from "node:test";
import { createXlsxAgent, type XlsxWorkbookStore } from "../../../../packages/react-xlsx/src/agent/index.ts";
import { withEditHistory, type EditTurn } from "./outcomes.ts";

test("follow-up context reflects review, partial acceptance, undo, redo, discard and invalidation", async () => {
  let revision = 0;
  let applied = false;
  const store: XlsxWorkbookStore = {
    getState: () => ({
      identity: "test",
      revision,
      activeSheet: "Grid",
      selection: null,
      sheets: [],
      readOnly: false,
    }),
    inspectCell: (_, cell) => ({ value: applied && cell.col === 0 ? "23" : "", formula: "" }),
    async readCell() {
      return { value: "", formula: "" };
    },
    apply() {
      revision++;
      applied = true;
    },
  };
  const turns: EditTurn[] = [];
  function latest() {
    return JSON.parse(withEditHistory("{}", turns, store)).recentEditsNewestFirst[0];
  }
  async function stage() {
    const agent = createXlsxAgent(store, { edits: "propose" });
    const result = await agent.callTool("xlsx_edit", {
      sheet: "Grid",
      edits: [
        { address: "A1", kind: "value", text: "23" },
        { address: "B1", kind: "value", text: "12" },
      ],
    });
    assert.equal(result.structuredContent?.status, "proposed");
    const turn: EditTurn = {
      id: String(turns.length),
      revision,
      proposal: agent.getProposal(),
      tools: [{ name: "xlsx_edit" }],
    };
    turns.push(turn);
    return turn;
  }
  const turn = await stage();
  assert.equal(latest().status, "proposed");
  assert.equal(latest().applied, 0);
  turn.proposal!.setSelected(1, false);
  assert.equal(latest().applied, 0);
  turn.proposal!.accept();
  assert.equal(latest().applied, 1);
  assert.equal(latest().changes[0].status, "applied");
  assert.equal(latest().changes[1].status, "skipped");
  applied = false;
  turn.undone = true;
  revision++;
  assert.equal(latest().status, "undone");
  assert.equal(latest().changes[0].current, "");
  assert.equal(latest().applied, 0);
  applied = true;
  turn.undone = false;
  revision++;
  assert.equal(latest().changes[0].current, "23");
  assert.equal(latest().applied, 1);
  (await stage()).proposal!.discard();
  assert.equal(latest().status, "discarded");
  assert.equal(latest().applied, 0);
  await stage();
  revision++;
  assert.equal(latest().status, "stale");
  assert.equal(latest().applied, 0);
  turns.push({ id: "stop", tools: [{ name: "xlsx_edit" }], status: "Stopped" });
  assert.equal(latest().status, "not applied");
});
