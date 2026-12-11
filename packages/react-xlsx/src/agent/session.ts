import type { XlsxCellEdit } from "../types";
import { cellAddressToA1, parseXlsxRange } from "../range-reference.ts";
import { createProposal, type XlsxProposal } from "./proposal.ts";
import type { XlsxCellInfo, XlsxWorkbookStore } from "./store.ts";

export interface XlsxReadOptions {
  sheet?: string;
  range?: string;
  offset?: number;
}

export type XlsxReadResult = {
  sheet: string;
  range: string;
  cells: Array<XlsxCellInfo & { address: string }>;
  offset: number;
  scanned: number;
  nextOffset?: number;
};

export interface XlsxEditInput {
  address: string;
  kind: XlsxCellEdit["kind"];
  text: string;
}

export interface XlsxAgentOptions {
  readOnly?: boolean;
  onProposal?: (proposal: XlsxProposal) => void;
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
    if (kind === "numberFormat" && text.trim() && text.length <= 255) return { cell, kind, text };
    if (kind === "value") return { cell, kind, text };
    if (kind === "formula" && text.replace(/^=/, "").trim()) return { cell, kind, text };
    if (kind === "fill" && /^[a-f0-9]{6}$/i.test(text)) return { cell, kind, color: text };
    throw new Error("Expected a value, a formula, a number format, or a six-digit fill color.");
  });
}

export function createXlsxSession(store: XlsxWorkbookStore, options: XlsxAgentOptions = {}) {
  const initial = store.getState();
  let pending: ReturnType<typeof createProposal> | undefined;
  const mode = initial.readOnly || options.readOnly ? "off" : options.edits ?? "apply";

  function state() {
    if (options.signal?.aborted) throw new Error("The turn was stopped.");
    const current = store.getState();
    if (current.identity !== initial.identity) throw new Error("The workbook has changed.");
    return current;
  }
  function writable(sheet: string, checkRevision = true) {
    const current = state();
    if (
      mode === "off" ||
      current.readOnly ||
      sheet !== initial.activeSheet ||
      sheet !== current.activeSheet
    ) {
      throw new Error("The target worksheet is no longer editable in this turn.");
    }
    if (checkRevision && mode === "propose" && current.revision !== initial.revision)
      throw new Error("The workbook changed. Request a fresh proposal.");
  }
  async function scan(args: XlsxReadOptions, query = ""): Promise<XlsxReadResult> {
    const current = state();
    const parsed = args.range === undefined ? undefined : parseXlsxRange(String(args.range));
    const name = args.sheet ?? parsed?.sheetName ?? initial.activeSheet;
    const sheet = current.sheets.find((s) => s.name === name);
    if (!sheet) throw new Error("Unknown worksheet.");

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
        (!data.value && !data.formula && !data.fill && !data.numberFormat) ||
        (query && ![data.value, data.formula].some((text) => text.toLowerCase().includes(query)))
      )
        continue;
      cells.push({ address: cellAddressToA1(cell), ...data });
      characters += data.value.length + data.formula.length;
    }
    if (state().revision !== current.revision)
      throw new Error("The workbook changed during the read. Retry the call.");
    return {
      sheet: sheet.name,
      range: cellAddressToA1(range.start) + ":" + cellAddressToA1(range.end),
      offset: start,
      scanned: offset - start,
      cells,
      ...(offset < count ? { nextOffset: offset } : {}),
    };
  }

  function edit(sheet: string, input: readonly XlsxEditInput[], turnId = options.turnId) {
    const edits = parseEdits(input);
    function check(batch: XlsxCellEdit[]) {
      writable(sheet);
      const { allowEdit } = options;
      if (allowEdit && batch.some((edit) => !allowEdit(sheet, edit)))
        throw new Error("The edit falls outside the requested action.");
    }
    check(edits);
    if (mode === "apply") store.apply(sheet, edits, turnId);
    else {
      const entry =
        pending ??
        createProposal(
          sheet,
          store,
          (batch) => {
            check(batch);
            store.apply(sheet, batch, turnId);
          },
          () => {
            pending = undefined;
          }
        );
      entry.add(edits);
      if (!pending) {
        pending = entry;
        options.onProposal?.(entry.proposal);
      }
    }
    return {
      status: mode === "apply" ? "applied" : "proposed",
      count: edits.length,
      applied: mode === "apply" ? edits.length : 0,
      sheet,
      ...(mode === "propose" ? { message: "Staged only. No edits have been applied to the workbook." } : {}),
    };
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
        selections: initial.selections,
        sheets: current.sheets.map((s) => ({
          name: s.name,
          range: cellAddressToA1(s.used.start) + ":" + cellAddressToA1(s.used.end),
        })),
      });
    },
    getProposal: () => pending?.proposal,
    getRevision: () => state().revision,
    subscribe: store.subscribe?.bind(store),
    getXlsxBytes:
      store.getXlsxBytes &&
      (() => {
        state();
        return store.getXlsxBytes!();
      }),
    undo:
      store.undo &&
      (() => {
        writable(initial.activeSheet ?? "", false);
        store.undo!();
      }),
    redo:
      store.redo &&
      (() => {
        writable(initial.activeSheet ?? "", false);
        store.redo!();
      }),
    reveal:
      store.reveal &&
      ((range: string) => {
        const parsed = parseXlsxRange(range);
        const sheet = state().activeSheet;
        if (
          !sheet ||
          sheet !== initial.activeSheet ||
          !parsed ||
          parsed.kind !== "cells" ||
          (parsed.sheetName && parsed.sheetName !== sheet)
        )
          throw new Error("Expected a range on the active worksheet.");
        store.reveal!(sheet, parsed.range);
        return { sheet, range };
      }),
  };
}

export type XlsxSession = ReturnType<typeof createXlsxSession>;
