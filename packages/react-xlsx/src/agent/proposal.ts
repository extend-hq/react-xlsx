import type { XlsxCellEdit } from "../types";
import { cellAddressToA1 } from "../range-reference.ts";
import type { XlsxWorkbookStore } from "./store.ts";

export interface XlsxProposalEdit {
  operation: XlsxCellEdit;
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
  readonly edits: readonly XlsxCellEdit[];
  getSnapshot(): XlsxProposalSnapshot;
  setSelected(index: number, selected: boolean): void;
  subscribe(listener: () => void): () => void;
  accept(options?: { only?: readonly number[] }): void;
  discard(): void;
}

function formula(text: string) {
  return text.startsWith("=") ? text : "=" + text;
}

export function createProposal(
  sheet: string,
  store: XlsxWorkbookStore,
  apply: (edits: XlsxCellEdit[]) => void,
  close: () => void
) {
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
  function ensureOpen() {
    if (snapshot.status !== "open") throw new Error("This proposal has closed.");
  }
  function validate(index: number) {
    if (!Number.isInteger(index) || !snapshot.edits[index]) throw new Error("Invalid edit index.");
  }
  function key(edit: XlsxCellEdit) {
    return cellAddressToA1(edit.cell) + (edit.kind === "formula" ? "value" : edit.kind);
  }
  function add(batch: XlsxCellEdit[]) {
    ensureOpen();
    const edits = [...snapshot.edits];
    const selected = [...snapshot.selected];
    const indices = new Map(edits.map(({ operation }, i) => [key(operation), i]));
    for (const operation of batch) {
      const { cell, kind } = operation;
      const index = indices.get(key(operation)) ?? edits.length;
      if (index >= 1024) throw new Error("A proposal can contain up to 1024 cell edits.");
      if (index === edits.length) {
        selected.push(index);
        indices.set(key(operation), index);
      }
      const original = store.inspectCell?.(sheet, cell);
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
        kind === "fill" ? operation.color : kind === "formula" ? formula(operation.text) : operation.text;
      Object.freeze(cell);
      edits[index] = Object.freeze({
        operation: Object.freeze(operation),
        label: cellAddressToA1(cell),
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
      apply(acceptedIndices.map((i) => snapshot.edits[i].operation));
      update({ ...snapshot, status: "accepted", acceptedIndices });
    },
    discard() {
      if (snapshot.status === "open") update({ ...snapshot, status: "discarded" });
    },
  };
  return { proposal, add };
}
