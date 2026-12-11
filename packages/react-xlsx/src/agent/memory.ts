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

type Entry = { snapshot: Uint8Array; turnId?: string; sheet: string; changes: CellChange[] };

export function createXlsxMemoryStore(
  initial: Workbook,
  options: XlsxMemoryOptions = {},
  serialize?: (current: Workbook, changes: CellChange[]) => Uint8Array
): XlsxMemoryStore {
  const runtime = initial.constructor as typeof Workbook;
  let workbook = initial;
  const identity = {};
  let activeSheet =
    options.activeSheet ?? workbook.sheetNames[workbook.activeSheet] ?? workbook.sheetNames[0];
  const readOnly = Boolean(options.readOnly);
  let revision = 0;
  let changes: CellChange[] = [];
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
    to.push({ ...entry, snapshot, changes });
    changes = entry.changes;
    from.pop();
    activeSheet = entry.sheet;
    replace(restored);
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
    const last = history.at(-1);
    if (!turnId || turnId !== last?.turnId || last.sheet !== name || future.length) {
      history.push({ snapshot, turnId, sheet: name, changes });
      let size = history.reduce((sum, entry) => sum + entry.snapshot.byteLength, 0);
      while (history.length > 1 && (history.length > 32 || size > 64 * 1024 * 1024)) {
        size -= history.shift()!.snapshot.byteLength;
      }
    }
    future.length = 0;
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
      return serialize ? serialize(workbook, changes) : workbook.saveXlsxBytes();
    },
    dispose() {
      if (disposed) return;
      disposed = true;
      changes = [];
      serialize = undefined;
      listeners.clear();
      history.length = future.length = 0;
      workbook.free();
    },
  };
}
