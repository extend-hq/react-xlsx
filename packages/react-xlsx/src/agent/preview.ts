import type { XlsxAgentOperation } from "./commands.ts";
import type { XlsxCellEdit } from "../types";
import type { XlsxWorkbookStore } from "./store.ts";
import { cellAddressToA1 } from "../range-reference.ts";

export function writeBatch(
  store: XlsxWorkbookStore,
  batch: XlsxAgentOperation[],
  turnId?: string,
  signal?: AbortSignal
) {
  const active = store.getState().activeSheet;
  if (active && batch.every((op) => "cell" in op && (!op.sheet || op.sheet === active)))
    return store.apply(active, batch as XlsxCellEdit[], turnId);
  if (!store.applyOperations) throw new Error("Workbook commands require a compatible store.");
  return store.applyOperations(batch, turnId, signal);
}

export async function fork(store: XlsxWorkbookStore): Promise<XlsxWorkbookStore & { dispose(): void }> {
  if (store.createPreview) return store.createPreview();
  const state = structuredClone({ ...store.getState(), identity: null });
  const edits = new Map<string, XlsxCellEdit[]>();
  return {
    getState: () => state,
    apply(sheet, batch) {
      const target = state.sheets.find((s) => s.name === sheet);
      if (!target) throw new Error("Unknown worksheet.");
      const { start, end } = target.used;
      for (const edit of batch) {
        const { row, col } = edit.cell;
        start.row = Math.min(row, start.row);
        start.col = Math.min(col, start.col);
        end.row = Math.max(row, end.row);
        end.col = Math.max(col, end.col);
        const key = sheet + "!" + cellAddressToA1(edit.cell);
        edits.set(key, [...(edits.get(key) ?? []), edit]);
      }
    },
    async readCell(sheet, cell) {
      const info = { ...(await store.readCell(sheet, cell)) };
      for (const edit of edits.get(sheet + "!" + cellAddressToA1(cell)) ?? []) {
        if (edit.kind === "fill") {
          if (edit.color === "none") delete info.fill;
          else info.fill = edit.color;
        } else if (edit.kind === "numberFormat") info.numberFormat = edit.text;
        else {
          info.formula = edit.kind === "formula" ? edit.text.replace(/^=/, "") : "";
          info.value = edit.kind === "value" ? edit.text : "";
        }
      }
      return info;
    },
    dispose() {
      edits.clear();
    },
  };
}
