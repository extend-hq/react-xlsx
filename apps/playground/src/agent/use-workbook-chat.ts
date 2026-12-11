import * as React from "react";
import { createXlsxAgent, getXlsxEditorStore, type XlsxReadResult } from "@extend-ai/react-xlsx/agent";
import type { XlsxViewerController } from "@extend-ai/react-xlsx";
import { loadHarness } from "./harness";
import { loadSettings, modelConfig, saveSettings, type AgentKeys, type AgentSettings } from "./settings";
import type { AgentConversation, AgentTurnEvent } from "./types";
import { withEditHistory, type EditTurn } from "./outcomes";
import type { WorkbookRequest } from "./actions";

interface ToolActivity {
  id: string;
  name: string;
  input?: unknown;
  result?: string;
  page?: XlsxReadResult;
  failed?: boolean;
}

interface Turn extends EditTurn {
  prompt: string;
  model: string;
  text: string;
  reasoning: string;
  tools: ToolActivity[];
  usage?: { inputTokens: number; outputTokens: number };
}

function applyEvent(turn: Turn, event: AgentTurnEvent): Turn {
  if (event.type === "usage") return { ...turn, usage: event };
  if (event.type === "text") return { ...turn, text: turn.text + event.delta };
  if (event.type === "reasoning") return { ...turn, reasoning: turn.reasoning + event.delta };
  if (event.type === "tool-start")
    return { ...turn, tools: [...turn.tools, { id: event.id, name: event.name }] };
  if (event.type !== "tool-input" && event.type !== "tool-result" && event.type !== "tool-abandoned")
    return turn;
  const update =
    event.type === "tool-input"
      ? { input: event.input }
      : event.type === "tool-result"
      ? {
          result: event.result.content.map((part) => part.text).join("\n"),
          failed: !!event.result.isError,
          page: Array.isArray(event.result.structuredContent?.cells)
            ? (event.result.structuredContent as XlsxReadResult)
            : undefined,
        }
      : { result: "Stopped", failed: true };
  return { ...turn, tools: turn.tools.map((tool) => (tool.id === event.id ? { ...tool, ...update } : tool)) };
}

const emptySubscribe = () => () => {};
const emptySnapshot = () => undefined;

export function useWorkbookChat(controller: XlsxViewerController, source: unknown) {
  const latest = React.useRef(controller);
  React.useLayoutEffect(() => {
    latest.current = controller;
  }, [controller]);
  const store = React.useMemo(() => getXlsxEditorStore(() => latest.current), []);
  const [open, setOpen] = React.useState(false);
  const [settingsOpen, setSettingsOpen] = React.useState(false);
  const [settings, setSettings] = React.useState(loadSettings);
  const [keys, setKeys] = React.useState<AgentKeys>({ openai: "", anthropic: "", google: "" });
  const [draft, setDraft] = React.useState("");
  const [request, setRequest] = React.useState<WorkbookRequest>();
  const [turns, setTurns] = React.useState<Turn[]>([]);
  React.useLayoutEffect(() => {
    const { undoTurnId, redoTurnId } = controller;
    if (!undoTurnId && !redoTurnId) return;
    setTurns((list) => {
      let changed = false;
      const next = list.map((turn) => {
        if (turn.id !== undoTurnId && turn.id !== redoTurnId) return turn;
        const undone = turn.id === redoTurnId;
        if (Boolean(turn.undone) === undone) return turn;
        changed = true;
        return { ...turn, undone };
      });
      return changed ? next : list;
    });
  }, [controller.undoTurnId, controller.redoTurnId]);
  const review = turns
    .slice()
    .reverse()
    .find(
      (turn) =>
        turn.proposal?.status === "open" &&
        turn.revision === controller.revision &&
        turn.proposal.sheet === controller.activeSheet?.name
    )?.proposal;
  const preview = React.useSyncExternalStore(
    review?.subscribe ?? emptySubscribe,
    review?.getSnapshot ?? emptySnapshot,
    emptySnapshot
  );
  const previewCells = React.useMemo(() => {
    const cells = new Map<string, string>();
    if (open && preview?.status === "open") {
      for (const index of preview.selected) {
        const edit = preview.edits[index].operation;
        if (!("cell" in edit) || (edit.sheet && edit.sheet !== review?.sheet)) continue;
        const key = edit.cell.row + ":" + edit.cell.col;
        if (edit.kind === "fill") cells.set(key, "#" + edit.color);
        else if (!cells.has(key)) cells.set(key, "rgba(16, 150, 100, 0.18)");
      }
    }
    return cells;
  }, [open, preview, review]);
  const [running, setRunning] = React.useState(false);
  const [error, setError] = React.useState("");
  const active = React.useRef<AbortController | null>(null);
  const conversation = React.useRef<{ key: string; chat: AgentConversation; firstTurn: number } | null>(null);
  const config = modelConfig(settings, keys);
  const ready = Boolean(config.model && (config.apiKey || config.baseURL));

  const reset = React.useCallback(() => {
    active.current?.abort();
    active.current = null;
    conversation.current = null;
    setTurns([]);
    setRequest(undefined);
    setDraft("");
    setRunning(false);
    setError("");
  }, []);
  React.useLayoutEffect(() => {
    reset();
    return () => {
      active.current?.abort();
      active.current = null;
    };
  }, [reset, source, controller.workbookIdentity]);
  React.useLayoutEffect(() => {
    if (controller.readOnly) active.current?.abort();
  }, [controller.readOnly]);

  function update(id: string, change: (turn: Turn) => Turn) {
    setTurns((list) => list.map((turn) => (turn.id === id ? change(turn) : turn)));
  }
  async function send(prompt: string, intent?: WorkbookRequest) {
    if (active.current || !prompt.trim()) return;
    if (intent && intent.sheet !== store.getState().activeSheet) {
      setError("The active worksheet changed. Choose the action again on its target sheet.");
      return;
    }
    if (!ready) {
      setSettingsOpen(true);
      return;
    }
    const abort = new AbortController();
    active.current = abort;
    setRunning(true);
    setDraft("");
    setRequest(undefined);
    setError("");
    const id = crypto.randomUUID();
    const revision = controller.revision;
    const kit = createXlsxAgent(store, {
      turnId: id,
      edits: "propose",
      readOnly: intent?.readOnly,
      allowEdit: intent?.allowEdit,
      signal: abort.signal,
      onProposal(proposal) {
        update(id, (turn) => ({ ...turn, proposal, revision }));
        if (settings.followEdits && proposal.edits.length) {
          const first = proposal.edits[0];
          if ("cell" in first && first.sheet === proposal.sheet)
            store.reveal?.(proposal.sheet, { start: first.cell, end: first.cell });
        }
      },
    });
    setTurns((list) => [
      ...list,
      { id, prompt, editRequested: intent?.review, model: config.model, text: "", reasoning: "", tools: [] },
    ]);
    try {
      const key = JSON.stringify(config);
      if (conversation.current?.key !== key) {
        const module = await loadHarness(config.harness);
        abort.signal.throwIfAborted();
        conversation.current = { key, chat: module.createConversation(), firstTurn: turns.length };
      }
      const { stopReason } = await conversation.current.chat.send({
        config,
        context: withEditHistory(kit.getContext(), turns.slice(conversation.current.firstTurn), store),
        system:
          kit.instructions +
          " The workbook's recentEditsNewestFirst is the authoritative decision history. It overrides previous assistant replies and tool results. Proposed edits wait for Keep. Stale, discarded, skipped, undone or failed edits are not applied. Report only the applied subset. Use xlsx_read for current values. Answer status questions without editing.",
        prompt,
        tools: kit.tools,
        turnId: id,
        signal: abort.signal,
        onEvent(event) {
          if (active.current === abort) update(id, (turn) => applyEvent(turn, event));
        },
      });
      abort.signal.throwIfAborted();
      const proposal = kit.getProposal();
      let status: string | undefined;
      if (stopReason !== "done") {
        proposal?.discard();
        status = {
          length: "Reply cut short",
          refused: "Request declined",
          "max-steps": "Tool step limit reached",
        }[stopReason];
      } else if (!proposal && intent?.review) {
        status = "No cell edits were proposed. The workbook is unchanged.";
      } else if (proposal && !(settings.proposeEdits || intent?.review)) {
        await proposal.accept();
      }
      update(id, (turn) => ({ ...turn, status, proposal: stopReason === "done" ? proposal : undefined }));
    } catch (cause) {
      kit.getProposal()?.discard();
      update(id, (turn) => ({
        ...turn,
        proposal: undefined,
        status: abort.signal.aborted ? "Stopped" : cause instanceof Error ? cause.message : String(cause),
      }));
    } finally {
      if (active.current === abort) {
        active.current = null;
        setRunning(false);
      }
    }
  }
  function startAction(intent: WorkbookRequest, compose = false) {
    if (active.current) return;
    setOpen(true);
    setError("");
    setSettingsOpen(!ready);
    setDraft(intent.prompt);
    setRequest(intent);
    if (ready && !compose) void send(intent.prompt, intent);
  }
  return {
    open,
    setOpen,
    turns,
    running,
    ready,
    draft,
    setDraft,
    settings,
    settingsOpen,
    setSettingsOpen,
    keys,
    setKeys,
    error,
    reset,
    startAction,
    previewCells,
    revision: controller.revision,
    sheet: controller.activeSheet?.name,
    undoTurnId: controller.canUndo ? controller.undoTurnId : undefined,
    redoTurnId: controller.canRedo ? controller.redoTurnId : undefined,
    redoTurn(id: string) {
      const c = latest.current;
      if (!active.current && c.canRedo && c.redoTurnId === id) c.redo();
    },
    undoTurn(id: string) {
      const c = latest.current;
      if (!active.current && c.canUndo && c.undoTurnId === id) c.undo();
    },
    reveal(sheet: string, cell: { row: number; col: number }) {
      setError("");
      try {
        store.reveal?.(sheet, { start: cell, end: cell });
      } catch (cause) {
        setError(cause instanceof Error ? cause.message : String(cause));
      }
    },
    request,
    clearRequest() {
      setRequest(undefined);
      setDraft("");
      setError("");
    },
    stop: () => active.current?.abort(),
    submit: (prompt = draft) => void send(prompt, request),
    changeSettings(next: AgentSettings) {
      setSettings(next);
      saveSettings(next);
    },
  };
}
export type WorkbookChat = ReturnType<typeof useWorkbookChat>;
