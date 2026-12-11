import type { XlsxCellEdit } from "../types";
import { cellAddressToA1, parseXlsxRange } from "../range-reference.ts";
import type { XlsxWorkbookStore } from "./store.ts";

export interface XlsxReadOptions {
  sheet?: string;
  range?: string;
  offset?: number;
}

export interface XlsxEditInput {
  address: string;
  kind: "value" | "formula" | "fill";
  text: string;
}

export interface XlsxProposal {
  readonly sheet: string;
  readonly edits: readonly XlsxCellEdit[];
  accept(): void;
  discard(): void;
}

export interface XlsxAgentOptions {
  readOnly?: boolean;
  edits?: "apply" | "propose" | "off";
  allowEdit?: (sheet: string, edit: XlsxCellEdit) => boolean;
  signal?: AbortSignal;
  turnId?: string;
}

function parseEdits(input: unknown): XlsxCellEdit[] {
  if (!Array.isArray(input) || !input.length || input.length > 256) throw new Error("Supply 1–256 edits.");
  return input.map((item) => {
    if (!item || typeof item !== "object") throw new Error("Expected a cell edit.");
    const { address, kind, text } = item;
    const parsed = typeof address === "string" && parseXlsxRange(address);
    if (
      !parsed ||
      parsed.kind !== "cells" ||
      parsed.sheetName ||
      String(address).includes(":") ||
      typeof text !== "string" ||
      text.length > 32767
    ) {
      throw new Error("Each edit requires one A1 address and cell text.");
    }
    const cell = parsed.range.start;
    if (kind === "value") return { cell, kind, text };
    if (kind === "formula" && text.replace(/^=/, "").trim()) return { cell, kind, text };
    if (kind === "fill" && /^[a-f0-9]{6}$/i.test(text)) return { cell, kind, color: text };
    throw new Error("Expected a value, a formula, or a six-digit fill color.");
  });
}

export function createXlsxSession(store: XlsxWorkbookStore, options: XlsxAgentOptions = {}) {
  const initial = store.getState();
  let pending: XlsxCellEdit[] = [];
  let proposal: XlsxProposal | undefined;
  const mode = initial.readOnly || options.readOnly ? "off" : options.edits ?? "apply";

  function state() {
    if (options.signal?.aborted) throw new Error("The turn was stopped.");
    const current = store.getState();
    if (current.identity !== initial.identity) throw new Error("The workbook has changed.");
    return current;
  }
  function writable(sheet: string) {
    const current = state();
    if (
      mode === "off" ||
      current.readOnly ||
      sheet !== initial.activeSheet ||
      sheet !== current.activeSheet
    ) {
      throw new Error("The target worksheet is no longer editable in this turn.");
    }
    if (mode === "propose" && current.revision !== initial.revision)
      throw new Error("The workbook changed. Request a fresh proposal.");
  }
  async function scan(args: XlsxReadOptions, query = "") {
    const current = state();
    const name = args.sheet ?? initial.activeSheet;
    const sheet = current.sheets.find((s) => s.name === name);
    if (!sheet) throw new Error("Unknown worksheet.");

    const parsed = args.range === undefined ? undefined : parseXlsxRange(String(args.range));
    if (
      args.range !== undefined &&
      (!parsed || parsed.kind !== "cells" || (parsed.sheetName && parsed.sheetName !== sheet.name))
    )
      throw new Error("Invalid worksheet range.");
    const range = parsed?.range ?? sheet.used;
    const width = range.end.col - range.start.col + 1;
    const count = width * (range.end.row - range.start.row + 1);
    let offset = args.offset ?? 0;
    if (typeof offset !== "number" || !Number.isSafeInteger(offset) || offset < 0)
      throw new Error("Invalid offset.");
    const start = offset;
    const cells = [];
    let characters = 0;
    for (; offset < count && offset < start + (query ? 1024 : 128) && characters < 24000; offset++) {
      state();
      const cell = {
        row: range.start.row + Math.floor(offset / width),
        col: range.start.col + (offset % width),
      };
      const data = await store.readCell(sheet.name, cell);
      if (
        (!data.value && !data.formula) ||
        (query && ![data.value, data.formula].some((text) => text.toLowerCase().includes(query)))
      )
        continue;
      cells.push({ address: cellAddressToA1(cell), ...data });
      characters += data.value.length + data.formula.length;
    }
    if (state().revision !== current.revision)
      throw new Error("The workbook changed during the read. Retry the call.");
    return { sheet: sheet.name, cells, ...(offset < count ? { nextOffset: offset } : {}) };
  }

  function edit(sheet: string, input: readonly XlsxEditInput[]) {
    const edits = parseEdits(input);
    writable(sheet);
    const { allowEdit } = options;
    if (allowEdit && edits.some((edit) => !allowEdit(sheet, edit)))
      throw new Error("The edit falls outside the requested action.");
    if (mode === "apply") store.apply(sheet, edits);
    else {
      if (pending.length + edits.length > 1024)
        throw new Error("A proposal can contain up to 1024 cell edits.");
      pending.push(...edits);
      if (!proposal) {
        const entry: XlsxProposal = {
          sheet,
          get edits() {
            return pending.map((edit) => ({ ...edit, cell: { ...edit.cell } }));
          },
          accept() {
            if (proposal !== entry) throw new Error("This proposal has closed.");
            writable(sheet);
            store.apply(sheet, pending);
            entry.discard();
          },
          discard() {
            if (proposal === entry) {
              pending = [];
              proposal = undefined;
            }
          },
        };
        proposal = entry;
      }
    }
    return { status: mode === "apply" ? "applied" : "proposed", count: edits.length };
  }

  return {
    mode,
    assertCurrent: state,
    read: (args: XlsxReadOptions = {}) => scan(args),
    find(args: XlsxReadOptions & { query: string }) {
      if (typeof args.query !== "string" || !args.query) throw new Error("Supply a search query.");
      return scan(args, args.query.toLowerCase());
    },
    edit,
    getContext() {
      const current = state();
      return JSON.stringify({
        activeSheet: initial.activeSheet,
        selection: initial.selection,
        sheets: current.sheets.map((s) => ({
          name: s.name,
          range: cellAddressToA1(s.used.start) + ":" + cellAddressToA1(s.used.end),
        })),
      });
    },
    getProposal: () => proposal,
  };
}

export type XlsxSession = ReturnType<typeof createXlsxSession>;
