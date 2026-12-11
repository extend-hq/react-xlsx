import type { XlsxSession } from "./session.ts";
import { completeString, partialField, readPartialJson, type PartialJson } from "./partial-json.ts";
import { describeCommand, type XlsxAgentOperation } from "./commands.ts";
import { cellAddressToA1 } from "../range-reference.ts";
import type { AgentToolResult } from "./tool.ts";

export type XlsxToolStreamEvent =
  | { type: "tool-start"; id: string; name: string }
  | { type: "tool-input-delta"; id: string; delta: string }
  | { type: "tool-input"; id: string; input: unknown }
  | { type: "tool-result"; id: string; result: AgentToolResult }
  | { type: "tool-abandoned"; id: string };

export interface XlsxLiveEdit {
  toolCallId: string;
  operation: XlsxAgentOperation;
  label: string;
  after: string;
}
function value(item: PartialJson): unknown {
  if (item.type === "object")
    return Object.fromEntries(Array.from(item.entries, ([key, v]) => [key, value(v)]));
  if (item.type === "array") return item.items.map(value);
  return item.value;
}
function drafts(text: string) {
  const ops = partialField(readPartialJson(text), "ops");
  if (ops?.type !== "array") return [];
  return ops.items
    .slice(0, 256)
    .filter((item) => {
      if (item.complete) return true;
      const op = completeString(partialField(item, "op"));
      return (
        (op === "setValue" || op === "setFormula") &&
        completeString(partialField(item, "sheet")) &&
        completeString(partialField(item, "address"))
      );
    })
    .map(value);
}
export function createLiveEdits(session: XlsxSession) {
  const calls = new Map<string, { text: string; input?: unknown }>();
  const listeners = new Set<() => void>();
  let writing: readonly XlsxLiveEdit[] = [];
  let timer: ReturnType<typeof setTimeout> | undefined;
  function flush() {
    clearTimeout(timer);
    timer = undefined;
    const next: XlsxLiveEdit[] = [];
    for (const [toolCallId, call] of calls) {
      const ops =
        call.input === undefined ? drafts(call.text) : (call.input as { ops?: unknown[] } | null)?.ops;
      if (!Array.isArray(ops)) continue;
      for (const raw of ops.slice(0, 256)) {
        try {
          const operation = session.previewOperation(raw);
          if ("cell" in operation) {
            const label = operation.sheet + "!" + cellAddressToA1(operation.cell);
            const after = operation.kind === "fill" ? operation.color : operation.text;
            next.push({ toolCallId, operation, label, after });
          } else next.push({ toolCallId, operation, ...describeCommand(operation) });
        } catch {
          continue;
        }
      }
    }
    if (!writing.length && !next.length) return;
    writing = next;
    for (const listener of listeners) listener();
  }
  function handle(event: XlsxToolStreamEvent) {
    const { id } = event;
    if (event.type === "tool-start" && event.name === "xlsx_edit" && session.mode !== "off")
      calls.set(id, { text: "" });
    const call = calls.get(id);
    if (!call) return;
    if (event.type === "tool-input-delta") {
      call.text += event.delta;
      if (call.text.length > 512000) calls.delete(id);
      timer ??= setTimeout(flush, 40);
    } else if (event.type === "tool-input") {
      call.input = event.input;
      flush();
    } else if (event.type === "tool-abandoned" || event.type === "tool-result") {
      calls.delete(id);
      flush();
    }
  }
  return {
    handle,
    flush,
    getWriting: () => writing,
    subscribe(listener: () => void) {
      listeners.add(listener);
      return () => {
        listeners.delete(listener);
      };
    },
    settle() {
      calls.clear();
      flush();
    },
  };
}
