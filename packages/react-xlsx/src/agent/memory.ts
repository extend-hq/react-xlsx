import { inspectWorkbook } from "./inspect.ts";
import type { CellChange } from "../cell-package";
import type { Workbook } from "../duke-sheets/generated/duke_sheets_wasm.js";
import type { XlsxCellAddress, XlsxCellEdit } from "../types";
import { validateCellEdit, writeCellEdit } from "../cell-input.ts";
import { findIntersectingPivot, readPivotTables } from "../pivots.ts";
import { tryRecalculate } from "../safe-calculate.ts";
import { cellFormatting, type XlsxWorkbookState, type XlsxWorkbookStore } from "./store.ts";

export interface XlsxMemoryOptions {
  activeSheet?: string;
  locale?: string;
  readOnly?: boolean;
}

export interface XlsxMemoryStore extends XlsxWorkbookStore {
  getXlsxBytes(): Promise<Uint8Array>;
  setActiveSheet(name: string): void;
  undo(): void;
  redo(): void;
  subscribe(listener: () => void): () => void;
  dispose(): void;
}

type Entry = {
  base?: Uint8Array;
  snapshot: Uint8Array;
  turnId?: string;
  sheet: string;
  changes: CellChange[];
};

export function createXlsxMemoryStore(
  initial: Workbook,
  options: XlsxMemoryOptions = {},
  serialize?: (current: Workbook, changes: CellChange[], base?: Uint8Array) => Uint8Array,
  execute?: typeof import("./package/index").applyWorkbookCommands
): XlsxMemoryStore {
  const runtime = initial.constructor as typeof Workbook;
  let workbook = initial;
  const identity = {};
  let activeSheet =
    options.activeSheet ?? workbook.sheetNames[workbook.activeSheet] ?? workbook.sheetNames[0];
  const readOnly = Boolean(options.readOnly);
  let revision = 0;
  let changes: CellChange[] = [];
  let base: Uint8Array | undefined;
  let disposed = false;
  const history: Entry[] = [];
  const future: Entry[] = [];
  const listeners = new Set<() => void>();
  let sheets: XlsxWorkbookState["sheets"] | undefined;

  function check() {
    if (disposed) throw new Error("The workbook has closed.");
  }
  function indexOf(name: string) {
    check();
    const index = workbook.sheetNames.indexOf(name);
    if (index < 0) throw new Error("Unknown worksheet.");
    return index;
  }
  indexOf(activeSheet);

  function inspectCell(name: string, { row, col }: XlsxCellAddress) {
    const sheet = workbook.getSheet(indexOf(name));
    try {
      return {
        value: sheet.getFormattedValueAt(row, col) ?? "",
        formula: sheet.getFormulaAt(row, col) ?? "",
        ...cellFormatting(sheet.getCellStyleAt(row, col)),
      };
    } finally {
      sheet.free();
    }
  }
  function emit() {
    for (const listener of listeners) listener();
  }
  function replace(next: Workbook) {
    workbook.free();
    workbook = next;
    revision++;
    sheets = undefined;
    emit();
  }
  function restore(from: Entry[], to: Entry[]) {
    check();
    const entry = from.at(-1);
    if (readOnly || !entry) return;
    const snapshot = workbook.exportSnapshot();
    const restored = runtime.fromSnapshot(entry.snapshot);
    to.push({ ...entry, sheet: activeSheet, snapshot, changes, base });
    base = entry.base;
    changes = entry.changes;
    from.pop();
    activeSheet = entry.sheet;
    replace(restored);
  }
  function record(snapshot: Uint8Array, turnId?: string) {
    if (!turnId || turnId !== history.at(-1)?.turnId || future.length) {
      history.push({ snapshot, base, changes, sheet: activeSheet, turnId });
      let size = history.reduce((sum, e) => sum + e.snapshot.byteLength + (e.base?.byteLength ?? 0), 0);
      while (history.length > 1 && (history.length > 32 || size > 64 * 1024 * 1024)) {
        const first = history.shift()!;
        size -= first.snapshot.byteLength + (first.base?.byteLength ?? 0);
      }
    }
    future.length = 0;
  }
  function apply(name: string, edits: readonly XlsxCellEdit[], turnId?: string) {
    const index = indexOf(name);
    if (readOnly || name !== activeSheet) throw new Error("Worksheet is not editable.");
    if (!edits.length) return;
    const snapshot = workbook.exportSnapshot();
    const next = runtime.fromSnapshot(snapshot);
    try {
      const sheet = next.getSheet(index);
      try {
        const pivots = readPivotTables(next);
        for (const edit of edits) {
          const { cell } = edit;
          validateCellEdit(
            sheet,
            edit,
            Boolean(findIntersectingPivot(pivots, name, { start: cell, end: cell }))
          );
        }
        for (const edit of edits) writeCellEdit(sheet, edit, options.locale ?? "en-US");
      } finally {
        sheet.free();
      }
      const result = tryRecalculate(next);
      if (!result.calculated) throw result.error;
    } catch (error) {
      next.free();
      throw error;
    }
    record(snapshot, turnId);
    const byTarget = new Map<string, CellChange>();
    for (const change of [
      ...changes,
      ...edits.map(({ cell, kind }) => ({ ...cell, kind, sheetIndex: index })),
    ]) {
      const key = [
        change.sheetIndex,
        change.row,
        change.col,
        change.kind === "formula" ? "value" : change.kind,
      ].join(":");
      byTarget.set(key, change);
    }
    changes = [...byTarget.values()];
    replace(next);
  }

  return {
    async createPreview() {
      check();
      const source = serialize?.(workbook, changes, base);
      return createXlsxMemoryStore(
        runtime.fromSnapshot(workbook.exportSnapshot()),
        { activeSheet, locale: options.locale },
        serialize && ((next, edits, bytes) => serialize!(next, edits, bytes ?? source)),
        execute
      );
    },
    getState() {
      check();
      sheets ??= workbook.sheetNames.map((name, index) => {
        const sheet = workbook.getSheet(index);
        try {
          const [r, c, y, x] = sheet.usedRange() ?? [0, 0, 0, 0];
          return { name, used: { start: { row: r, col: c }, end: { row: y, col: x } } };
        } finally {
          sheet.free();
        }
      });
      return { identity, activeSheet, selection: null, readOnly, revision, sheets };
    },
    setActiveSheet(name) {
      indexOf(name);
      activeSheet = name;
      emit();
    },
    inspectCell,
    inspect(sheet, range) {
      check();
      return inspectWorkbook(workbook, sheet, range);
    },
    applyOperations: execute
      ? (ops, id, signal) => {
          check();
          signal?.throwIfAborted();
          if (readOnly) throw new Error("Read-only workbook.");
          const bytes = execute(
            runtime,
            serialize ? serialize(workbook, changes, base) : workbook.saveXlsxBytes(),
            ops,
            options.locale
          );
          const next = runtime.fromBytes(bytes);
          record(workbook.exportSnapshot(), id);
          base = bytes;
          changes = [];
          for (const op of ops)
            if (op.kind === "xlsx_sheet" && op.action === "rename" && op.sheet === activeSheet)
              activeSheet = op.newName!;
          if (!next.sheetNames.includes(activeSheet)) activeSheet = next.sheetNames[0];
          replace(next);
        }
      : undefined,
    readCell: async (name, cell) => inspectCell(name, cell),
    apply,
    undo: () => restore(history, future),
    redo: () => restore(future, history),
    subscribe(listener) {
      check();
      listeners.add(listener);
      return () => listeners.delete(listener);
    },
    async getXlsxBytes() {
      check();
      return serialize ? serialize(workbook, changes, base) : workbook.saveXlsxBytes();
    },
    dispose() {
      if (disposed) return;
      disposed = true;
      changes = [];
      serialize = undefined;
      base = undefined;
      listeners.clear();
      history.length = future.length = 0;
      workbook.free();
    },
  };
}
