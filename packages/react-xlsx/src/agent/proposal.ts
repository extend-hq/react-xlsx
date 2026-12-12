import { dependencies } from "./batch.ts";
import { operationName } from "./ops.ts";
import { describeCommand, type XlsxAgentOperation } from "./commands.ts";
import { cellAddressToA1 } from "../range-reference.ts";
import type { XlsxWorkbookStore } from "./store.ts";

export interface XlsxProposalEdit {
  operation: XlsxAgentOperation;
  label: string;
  before?: string;
  after: string;
}

export interface XlsxProposalSnapshot {
  status: "open" | "accepted" | "discarded";
  edits: readonly XlsxProposalEdit[];
  selected: readonly number[];
  acceptedIndices: readonly number[];
}

export interface XlsxProposal {
  readonly sheet: string;
  readonly status: XlsxProposalSnapshot["status"];
  readonly edits: readonly XlsxAgentOperation[];
  isCurrent(store: XlsxWorkbookStore): boolean;
  getSnapshot(): XlsxProposalSnapshot;
  setSelected(index: number, selected: boolean): void;
  subscribe(listener: () => void): () => void;
  accept(options?: { only?: readonly number[] }): void | Promise<void>;
  discard(): void;
}

function formula(text: string) {
  return text.startsWith("=") ? text : "=" + text;
}

export function selectedOperations(snapshot: XlsxProposalSnapshot, indices = snapshot.selected) {
  const deps = dependencies();
  const selected = new Set(indices);
  const batch: XlsxAgentOperation[] = [];
  snapshot.edits.forEach(({ operation }, index) => {
    if (selected.has(index)) {
      deps.check(operation);
      batch.push(operation);
    } else deps.block({ ...operation, op: operationName(operation) });
  });
  return batch;
}

export function createProposal(
  sheet: string,
  store: XlsxWorkbookStore,
  apply: (edits: XlsxAgentOperation[]) => void | Promise<void>,
  close: () => void
) {
  const { identity, revision } = store.getState();
  let snapshot: XlsxProposalSnapshot = { status: "open", edits: [], selected: [], acceptedIndices: [] };
  const listeners = new Set<() => void>();
  function update(next: XlsxProposalSnapshot) {
    snapshot = Object.freeze({
      ...next,
      edits: Object.freeze(next.edits),
      selected: Object.freeze(next.selected),
      acceptedIndices: Object.freeze(next.acceptedIndices),
    });
    if (next.status !== "open") close();
    for (const listener of listeners) listener();
  }
  let applying = false;
  function ensureOpen() {
    if (applying) throw new Error("Changes are being applied.");
    if (snapshot.status !== "open") throw new Error("This proposal has closed.");
  }
  function validate(index: number) {
    if (!Number.isInteger(index) || !snapshot.edits[index]) throw new Error("Invalid edit index.");
  }
  function key(edit: XlsxAgentOperation) {
    return "cell" in edit
      ? JSON.stringify([edit.sheet ?? sheet, cellAddressToA1(edit.cell)]) +
          (edit.kind === "formula" ? "value" : edit.kind)
      : "";
  }
  function add(batch: XlsxAgentOperation[]) {
    ensureOpen();
    const edits = [...snapshot.edits];
    const selected = [...snapshot.selected];
    const indices = new Map<string, number>();
    edits.forEach(({ operation }, i) => {
      if ("cell" in operation) indices.set(key(operation), i);
      else indices.clear();
    });
    for (const operation of batch) {
      if (!("cell" in operation)) {
        if (edits.length >= 1024 || edits.filter((e) => !("cell" in e.operation)).length >= 64)
          throw new Error("Proposal is too large.");
        indices.clear();
        selected.push(edits.length);
        edits.push(Object.freeze({ operation, ...describeCommand(operation) }));
        continue;
      }
      const { cell, kind } = operation;
      const index = indices.get(key(operation)) ?? edits.length;
      if (index >= 1024) throw new Error("A proposal can contain up to 1024 cell edits.");
      if (index === edits.length) {
        selected.push(index);
        indices.set(key(operation), index);
      }
      const target = operation.sheet ?? sheet;
      const original =
        store.getState().sheets.some((s) => s.name === target) && !edits.some((e) => !("cell" in e.operation))
          ? store.inspectCell?.(target, cell)
          : undefined;
      const before = !original
        ? undefined
        : kind === "fill"
        ? original.fill ?? ""
        : kind === "numberFormat"
        ? original.numberFormat ?? "General"
        : original.formula
        ? formula(original.formula)
        : original.value;
      const after =
        kind === "fill"
          ? operation.color === "none"
            ? ""
            : operation.color
          : kind === "formula"
          ? formula(operation.text)
          : operation.text;
      Object.freeze(cell);
      edits[index] = Object.freeze({
        operation: Object.freeze(operation),
        label: (target === sheet ? "" : target + "!") + cellAddressToA1(cell),
        before,
        after,
      });
    }
    update({ ...snapshot, edits, selected });
  }

  const proposal: XlsxProposal = {
    sheet,
    get status() {
      return snapshot.status;
    },
    get edits() {
      return snapshot.edits.map((edit) => edit.operation);
    },
    isCurrent(source) {
      const current = source.getState();
      return snapshot.status === "open" && current.identity === identity && current.revision === revision;
    },
    getSnapshot: () => snapshot,
    subscribe(listener) {
      listeners.add(listener);
      return () => listeners.delete(listener);
    },
    setSelected(index, selected) {
      ensureOpen();
      validate(index);
      const next = new Set(snapshot.selected);
      if (selected) next.add(index);
      else next.delete(index);
      update({ ...snapshot, selected: [...next].sort((a, b) => a - b) });
    },
    accept({ only = snapshot.selected } = {}) {
      ensureOpen();
      const acceptedIndices = [...new Set(only)].sort((a, b) => a - b);
      if (!acceptedIndices.length) throw new Error("Select at least one edit.");
      acceptedIndices.forEach(validate);
      const batch = selectedOperations(snapshot, acceptedIndices);
      const finish = () => update({ ...snapshot, status: "accepted", acceptedIndices });
      const result = apply(batch);
      if (result) {
        applying = true;
        return result.then(finish).finally(() => {
          applying = false;
        });
      }
      finish();
    },
    discard() {
      if (!applying && snapshot.status === "open") update({ ...snapshot, status: "discarded" });
    },
  };
  return { proposal, add };
}
