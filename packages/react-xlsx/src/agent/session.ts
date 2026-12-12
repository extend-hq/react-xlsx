import { evaluateBatch } from "./batch.ts";
import { fork, writeBatch } from "./preview.ts";
import {
  isCellOp,
  operationName,
  operationNames,
  parseOp,
  parseCellEdit,
  type XlsxOp,
  type XlsxOpName,
} from "./ops.ts";
import { parseCommand, type XlsxAgentOperation, type XlsxWorkbookCommand } from "./commands.ts";
import type { XlsxCellEdit } from "../types";
import { cellAddressToA1, parseXlsxRange } from "../range-reference.ts";
import { selectedOperations, createProposal, type XlsxProposal } from "./proposal.ts";
import type { XlsxCellInfo, XlsxWorkbookInspection, XlsxWorkbookStore } from "./store.ts";

export interface XlsxReadOptions {
  view?: "committed" | "proposed";
  sheet?: string;
  range?: string;
  offset?: number;
}

export type XlsxInspectResult = XlsxWorkbookInspection & { view: "committed" | "proposed" };

export type XlsxReadResult = {
  view: "committed" | "proposed";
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
  operations?: readonly XlsxOpName[];
  previewProposal?: XlsxProposal;
  onProposal?: (proposal: XlsxProposal) => void;
  edits?: "apply" | "propose" | "off";
  allowCommand?: (command: XlsxWorkbookCommand) => boolean;
  allowEdit?: (sheet: string, edit: XlsxCellEdit) => boolean;
  signal?: AbortSignal;
  turnId?: string;
}

function parseEdits(input: unknown): XlsxCellEdit[] {
  if (!Array.isArray(input) || !input.length || input.length > 256) throw new Error("Supply 1–256 edits.");
  return input.map((item) => {
    if (!item || typeof item !== "object") throw new Error("Expected a cell edit.");
    return parseCellEdit(item.address, item.kind, item.text);
  });
}

export function createXlsxSession(store: XlsxWorkbookStore, options: XlsxAgentOptions = {}) {
  const initial = store.getState();
  let pending: ReturnType<typeof createProposal> | undefined;
  let boundSheet = initial.activeSheet;
  const supportsCommands = !!store.applyOperations && !options.allowEdit;
  const operations = Object.freeze(
    operationNames.filter(
      (op) => (supportsCommands || isCellOp(op)) && (!options.operations || options.operations.includes(op))
    )
  );
  const modelOperations = store.createPreview ? operations : Object.freeze(operations.filter(isCellOp));
  const mode = initial.readOnly || options.readOnly || !operations.length ? "off" : options.edits ?? "apply";

  function state() {
    if (options.signal?.aborted) throw new Error("The turn was stopped.");
    const current = store.getState();
    if (current.identity !== initial.identity) throw new Error("The workbook has changed.");
    return current;
  }
  function writable(sheet: string, checkRevision = true) {
    const current = state();
    if (mode === "off" || current.readOnly || sheet !== boundSheet || sheet !== current.activeSheet) {
      throw new Error("The target worksheet is no longer editable in this turn.");
    }
    if (checkRevision && mode === "propose" && current.revision !== initial.revision)
      throw new Error("The workbook changed. Request a fresh proposal.");
  }
  function visibleProposal() {
    if (pending) return pending.proposal;
    const prior = options.previewProposal;
    if (prior?.isCurrent(store)) return prior;
  }
  async function withView<T>(
    requested: XlsxReadOptions["view"],
    run: (source: XlsxWorkbookStore, view: "proposed" | "committed") => Promise<T>
  ) {
    const current = state();
    if (requested !== undefined && requested !== "committed" && requested !== "proposed")
      throw new Error("Invalid view.");
    const proposal = visibleProposal();
    const snapshot = proposal?.getSnapshot();
    if (requested === "committed" || snapshot?.status !== "open" || current.revision !== initial.revision) {
      if (requested === "proposed") throw new Error("No current proposal.");
      return run(store, "committed");
    }
    const preview = await fork(store);
    try {
      if (snapshot.selected.length)
        await writeBatch(preview, selectedOperations(snapshot), "preview", options.signal);
      const result = await run(preview, "proposed");
      if (state().revision !== current.revision || visibleProposal()?.getSnapshot() !== snapshot)
        throw new Error("The proposal changed during the read.");
      return result;
    } finally {
      preview.dispose();
    }
  }
  async function scan(args: XlsxReadOptions, query = ""): Promise<XlsxReadResult> {
    const revision = state().revision;
    return withView(args.view, async (source, view) => {
      const current = source.getState();
      const parsed = args.range === undefined ? undefined : parseXlsxRange(String(args.range));
      const name = args.sheet ?? parsed?.sheetName ?? current.activeSheet;
      const sheet = current.sheets.find((s) => s.name === name);
      if (!sheet)
        throw new Error(
          "Unknown worksheet in " +
            view +
            " view. Available sheets: " +
            current.sheets.map((s) => s.name).join(", ") +
            (view === "committed" && visibleProposal()?.status === "open"
              ? ". Use view proposed for pending edits."
              : "")
        );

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
        const data = await source.readCell(sheet.name, cell);
        if (
          (!data.value && !data.formula && !data.fill && !data.numberFormat) ||
          (query && ![data.value, data.formula].some((text) => text.toLowerCase().includes(query)))
        )
          continue;
        cells.push({ address: cellAddressToA1(cell), ...data });
        characters += data.value.length + data.formula.length;
      }
      if (state().revision !== revision)
        throw new Error("The workbook changed during the read. Retry the call.");
      return {
        view,
        sheet: sheet.name,
        range: cellAddressToA1(range.start) + ":" + cellAddressToA1(range.end),
        offset: start,
        scanned: offset - start,
        cells,
        ...(offset < count ? { nextOffset: offset } : {}),
      };
    });
  }
  function checkOp(op: XlsxAgentOperation) {
    if (!operations.includes(operationName(op))) throw new Error("Operation is disabled.");
    if ("cell" in op) {
      if (
        (op.sheet && op.sheet !== boundSheet && !supportsCommands) ||
        (options.allowEdit && !options.allowEdit(boundSheet ?? "", op))
      )
        throw new Error("The edit falls outside the requested action.");
    } else if (!supportsCommands || (options.allowCommand && !options.allowCommand(op)))
      throw new Error("Workbook command is not permitted.");
  }

  function submit(
    operations: XlsxAgentOperation[],
    sheet: string,
    turnId = options.turnId,
    notifyAddition = false
  ) {
    const active = boundSheet ?? "";
    function check(batch: XlsxAgentOperation[]) {
      writable(active);
      batch.forEach(checkOp);
    }
    function apply(batch: XlsxAgentOperation[]) {
      check(batch);
      const result = writeBatch(store, batch, turnId, options.signal);
      const update = () => {
        if (batch.some((op) => op.kind === "xlsx_sheet" && op.sheet === active))
          boundSheet = store.getState().activeSheet;
      };
      if (result) return result.then(update);
      update();
    }
    const response = {
      status: mode === "apply" ? "applied" : "proposed",
      count: operations.length,
      applied: mode === "apply" ? operations.length : 0,
      sheet,
      ...(mode === "propose" ? { message: "Staged only. No edits have been applied to the workbook." } : {}),
    };
    if (mode === "apply") {
      const result = apply(operations);
      return result ? result.then(() => response) : response;
    }
    check(operations);
    const entry =
      pending ??
      createProposal(active, store, apply, () => {
        pending = undefined;
      });
    const previous = pending?.proposal.edits.at(-1);
    const op = operations[0];
    if (
      operations.length === 1 &&
      previous &&
      !("cell" in previous) &&
      !("cell" in op) &&
      op.kind === previous.kind &&
      op.action === previous.action &&
      op.sheet === previous.sheet
    ) {
      const same =
        Object.keys(op).length === Object.keys(previous).length &&
        Object.entries(op).every(([k, v]) => JSON.stringify(v) === JSON.stringify(Reflect.get(previous, k)));
      if (same)
        return {
          ...response,
          count: 0,
          message: "Already staged. Stop calling this command and wait for user review.",
        };
    }
    entry.add(operations);
    const notify = !pending || notifyAddition;
    pending = entry;
    if (notify) options.onProposal?.(entry.proposal);
    return response;
  }
  async function apply(input: readonly XlsxOp[], turnId = options.turnId) {
    if (!Array.isArray(input) || !input.length || input.length > 256)
      throw new Error("Supply 1–256 operations.");
    writable(boundSheet ?? "");
    const revision = state().revision;
    const snapshot = pending?.proposal.getSnapshot();
    const status = mode === "propose" ? "proposed" : "applied";
    const preview = await fork(store);
    try {
      if (snapshot?.selected.length)
        await writeBatch(preview, selectedOperations(snapshot), "preview", options.signal);
      const { accepted, results, refused } = await evaluateBatch(
        preview,
        input,
        modelOperations,
        checkOp,
        status,
        options.signal
      );
      if (revision !== state().revision || pending?.proposal.getSnapshot() !== snapshot)
        throw new Error("Workbook or proposal changed during editing. Retry the call.");
      const outcome = accepted.length ? await submit(accepted, boundSheet ?? "", turnId, true) : undefined;
      const count = outcome?.count ?? 0;
      return {
        status: !accepted.length ? "refused" : status,
        count,
        applied: status === "applied" ? count : 0,
        proposed: status === "proposed" ? count : 0,
        results,
        refused,
        message: outcome?.message,
      };
    } finally {
      preview.dispose();
    }
  }
  function edit(sheet: string, input: readonly XlsxEditInput[], turnId = options.turnId) {
    if (!sheet) throw new Error("Missing worksheet.");
    return submit(
      parseEdits(input).map((op) => ({ ...op, sheet })),
      sheet,
      turnId
    );
  }
  function command(input: XlsxWorkbookCommand, turnId = options.turnId) {
    const { kind, ...args } = input;
    const op = parseCommand(kind, args);
    return submit([op], op.sheet, turnId);
  }
  return {
    mode,
    supportsCommands,
    operations: modelOperations,
    apply,
    previewOperation(raw: unknown) {
      writable(boundSheet ?? "");
      const operation = parseOp(raw, modelOperations);
      checkOp(operation);
      return operation;
    },
    command,
    inspect: store.inspect
      ? (sheet?: string, range?: string, requested?: XlsxReadOptions["view"]) =>
          withView<XlsxInspectResult>(requested, async (source, view) => {
            if (!source.inspect) throw new Error("Inspection of pending edits requires a preview store.");
            return { ...source.inspect(sheet ?? source.getState().activeSheet ?? "", range), view };
          })
      : undefined,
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
        activeSheet: boundSheet,
        pending:
          current.revision === initial.revision && visibleProposal()?.status === "open"
            ? visibleProposal()?.getSnapshot().selected.length
            : 0,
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
        writable(boundSheet ?? "", false);
        store.undo!();
        boundSheet = store.getState().activeSheet;
      }),
    redo:
      store.redo &&
      (() => {
        writable(boundSheet ?? "", false);
        store.redo!();
        boundSheet = store.getState().activeSheet;
      }),
    reveal:
      store.reveal &&
      ((range: string) => {
        const parsed = parseXlsxRange(range);
        const sheet = state().activeSheet;
        if (
          !sheet ||
          sheet !== boundSheet ||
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
