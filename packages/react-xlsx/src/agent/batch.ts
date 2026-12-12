import { getFormulaReferences } from "../formula-references.ts";
import { cellAddressToA1 } from "../range-reference.ts";
import { describeCommand, type XlsxAgentOperation } from "./commands.ts";
import { parseOp, type XlsxOpName } from "./ops.ts";
import { writeBatch } from "./preview.ts";
import type { XlsxCellInfo, XlsxWorkbookStore } from "./store.ts";

type Item = { index: number; op: XlsxOpName; operation: XlsxAgentOperation };
export type XlsxEditResult = {
  index: number;
  op: XlsxOpName;
  sheet: string;
  status: "proposed" | "applied";
  address?: string;
  before?: XlsxCellInfo;
  after?: XlsxCellInfo;
  label?: string;
  change?: string;
};
export type XlsxEditRefusal = { index: number; op?: string; status: "refused"; reason: string };

export function dependencies() {
  const blockedSheets = new Set<string>();
  const blockedObjects = new Set<string>();
  function block(input: unknown) {
    if (!input || typeof input !== "object") return;
    const { op, sheet, newName, name } = input as Record<string, unknown>;
    if (typeof op !== "string") return;
    if (op === "renameSheet" && typeof newName === "string") blockedSheets.add(newName.toLowerCase());
    if (
      /^(createSheet|insertRows|insertColumns|deleteRows|deleteColumns)$/.test(op) &&
      typeof sheet === "string"
    )
      blockedSheets.add(sheet.toLowerCase());
    if (/^create(Table|Pivot|Chart)$/.test(op) && typeof name === "string")
      blockedObjects.add(op.slice(6) + ":" + name.toLowerCase());
  }
  function check(operation: XlsxAgentOperation) {
    const sheets = [
      operation.sheet,
      "sourceSheet" in operation ? operation.sourceSheet : null,
      "targetSheet" in operation ? operation.targetSheet : null,
    ];
    if (operation.kind === "formula")
      for (const ref of getFormulaReferences(
        operation.text.startsWith("=") ? operation.text : "=" + operation.text,
        operation.sheet ?? ""
      ))
        sheets.push(ref.sheetName);
    if (
      sheets.some((s) => s && blockedSheets.has(s.toLowerCase())) ||
      ("name" in operation &&
        blockedObjects.has(
          { xlsx_table: "Table", xlsx_pivot: "Pivot", xlsx_chart: "Chart" }[operation.kind] +
            ":" +
            operation.name.toLowerCase()
        ))
    )
      throw new Error("A required earlier operation was refused or excluded.");
  }
  return { block, check };
}

export async function evaluateBatch(
  preview: XlsxWorkbookStore,
  input: readonly unknown[],
  names: readonly XlsxOpName[],
  check: (op: XlsxAgentOperation) => void,
  status: "proposed" | "applied",
  signal?: AbortSignal
) {
  const accepted: XlsxAgentOperation[] = [];
  const results: XlsxEditResult[] = [];
  const refused: XlsxEditRefusal[] = [];
  const deps = dependencies();
  function refuse(index: number, error: unknown) {
    const raw = input[index];
    const op = raw && typeof raw === "object" ? Reflect.get(raw, "op") : undefined;
    refused.push({
      index,
      op: typeof op === "string" ? op : undefined,
      status: "refused",
      reason: error instanceof Error ? error.message : String(error),
    });
    deps.block(raw);
  }
  async function cells(items: Item[]) {
    if (!items.length) return;
    const read = ({ operation }: Item) =>
      "cell" in operation ? preview.readCell(operation.sheet!, operation.cell) : undefined;
    const batch = items.map((item) => item.operation);
    let before;
    try {
      before = await Promise.all(items.map(read));
      await writeBatch(preview, batch, "preview", signal);
    } catch (error) {
      signal?.throwIfAborted();
      if (items.length === 1) return refuse(items[0].index, error);
      const mid = Math.floor(items.length / 2);
      await cells(items.slice(0, mid));
      await cells(items.slice(mid));
      return;
    }
    accepted.push(...batch);
    for (const [i, item] of items.entries()) {
      const { operation, index, op } = item;
      if ("cell" in operation)
        results.push({
          index,
          op,
          status,
          sheet: operation.sheet!,
          address: cellAddressToA1(operation.cell),
          before: before[i],
          after: await read(item),
        });
    }
  }
  let group: Item[] = [];
  const targets = new Set<string>();
  async function flush() {
    await cells(group);
    group = [];
    targets.clear();
  }
  for (const [index, raw] of input.entries()) {
    signal?.throwIfAborted();
    let operation;
    try {
      operation = parseOp(raw, names);
      deps.check(operation);
      check(operation);
    } catch (error) {
      refuse(index, error);
      continue;
    }
    const op = (raw as { op: XlsxOpName }).op;
    if ("cell" in operation) {
      const key = operation.sheet + "!" + cellAddressToA1(operation.cell);
      if (targets.has(key)) await flush();
      targets.add(key);
      group.push({ index, op, operation });
      continue;
    }
    await flush();
    try {
      await writeBatch(preview, [operation], "preview", signal);
      accepted.push(operation);
      const { label, after } = describeCommand(operation);
      results.push({ index, op, status, sheet: operation.sheet, label, change: after });
    } catch (error) {
      signal?.throwIfAborted();
      refuse(index, error);
    }
  }
  await flush();
  return { accepted, results, refused: refused.sort((a, b) => a.index - b.index) };
}
