import type { XlsxProposal, XlsxWorkbookStore } from "@extend-ai/react-xlsx/agent";

export interface EditTurn {
  id: string;
  proposal?: XlsxProposal;
  revision?: number;
  undone?: boolean;
  editRequested?: boolean;
  status?: string;
  tools: readonly { name: string }[];
}

export function editOutcome(turn: EditTurn, revision: number) {
  const snapshot = turn.proposal?.getSnapshot();
  if (!snapshot)
    return turn.editRequested ||
      turn.tools.some(
        (tool) =>
          tool.name.startsWith("xlsx_") &&
          !["xlsx_read", "xlsx_select", "xlsx_find", "xlsx_inspect"].includes(tool.name)
      )
      ? "not applied"
      : undefined;
  if (snapshot.status === "discarded") return "discarded";
  if (snapshot.status === "open") return revision === turn.revision ? "proposed" : "stale";
  return turn.undone ? "undone" : "applied";
}

export function withEditHistory(context: string, turns: readonly EditTurn[], store: XlsxWorkbookStore) {
  const { revision } = store.getState();
  const recent = [];
  let remaining = 48;
  for (let i = turns.length - 1; i >= 0 && recent.length < 8; i--) {
    const turn = turns[i];
    const status = editOutcome(turn, revision);
    if (!status) continue;
    const proposal = turn.proposal;
    if (!proposal) {
      recent.push({ status, applied: 0 });
      continue;
    }
    const { edits, acceptedIndices } = proposal.getSnapshot();
    const kept = new Set(acceptedIndices);
    const applied = status === "applied" ? kept.size : 0;
    const changes = edits.slice(0, remaining).map(({ label, operation, after }, index) => {
      let current: string | undefined;
      try {
        const cell =
          "cell" in operation
            ? store.inspectCell?.(operation.sheet ?? proposal.sheet, operation.cell)
            : undefined;
        if (cell)
          current =
            operation.kind === "fill"
              ? cell.fill ?? ""
              : operation.kind === "numberFormat"
              ? cell.numberFormat ?? "General"
              : cell.formula || cell.value;
      } catch {
        current = undefined;
      }
      const skipped = (status === "applied" || status === "undone") && !kept.has(index);
      return {
        sheet: operation.sheet ?? proposal.sheet,
        address: label,
        kind: operation.kind,
        status: skipped ? "skipped" : status,
        requested: after.slice(0, 160),
        current: current?.slice(0, 160),
      };
    });
    remaining -= changes.length;
    recent.push({
      sheet: proposal.sheet,
      status,
      total: edits.length,
      applied,
      changes,
      omitted: edits.length - changes.length,
    });
  }
  if (!recent.length) return context;
  return JSON.stringify({ ...JSON.parse(context), revision, recentEditsNewestFirst: recent });
}
