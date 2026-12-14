import * as React from "react";
import {
  createXlsxAgent,
  getXlsxEditorStore,
  type XlsxLiveEdit,
  type XlsxEditRefusal,
  type XlsxReadResult,
} from "@extend-ai/react-xlsx/agent";
import type { XlsxViewerController } from "@extend-ai/react-xlsx";
import { loadHarness } from "./harness";
import { loadSettings, modelConfig, saveSettings, type AgentKeys, type AgentSettings } from "./settings";
import {
  AgentHarnessError,
  type AgentConversation,
  type AgentErrorKind,
  type AgentTurnEvent,
} from "./types";
import { withEditHistory, type EditTurn } from "./outcomes";
import type { WorkbookRequest } from "./actions";

export interface ToolActivity {
  inputText: string;
  id: string;
  name: string;
  input?: unknown;
  result?: string;
  proposed?: number;
  page?: XlsxReadResult;
  failed?: boolean;
  writing?: XlsxLiveEdit[];
  refused?: XlsxEditRefusal[];
}

type ChatPart = { type: "text" | "reasoning"; text: string } | { type: "tool"; index: number };

export interface Turn extends EditTurn {
  prompt: string;
  reviewed?: boolean;
  model: string;
  parts: ChatPart[];
  failure?: { kind: AgentErrorKind; message: string };
  tools: ToolActivity[];
  usage?: { inputTokens: number; outputTokens: number };
}

function applyEvent(turn: Turn, event: AgentTurnEvent): Turn {
  if (event.type === "usage") return { ...turn, usage: event };
  if (event.type === "text" || event.type === "reasoning") {
    const last = turn.parts.at(-1);
    const parts = turn.parts.slice();
    if (last && last.type === event.type) {
      parts[parts.length - 1] = { ...last, text: last.text + event.delta };
    } else {
      parts.push({ type: event.type, text: event.delta });
    }
    return { ...turn, parts };
  }
  if (event.type === "tool-start")
    return {
      ...turn,
      parts: [...turn.parts, { type: "tool", index: turn.tools.length }],
      tools: [...turn.tools, { id: event.id, name: event.name, inputText: "" }],
    };
  if (event.type === "tool-input-delta")
    return {
      ...turn,
      tools: turn.tools.map((tool) =>
        tool.id === event.id ? { ...tool, inputText: tool.inputText + event.delta } : tool
      ),
    };
  const update =
    event.type === "tool-input"
      ? { input: event.input, inputText: "" }
      : event.type === "tool-result"
      ? {
          result: event.result.content.map((part) => part.text).join("\n"),
          failed: !!event.result.isError,
          proposed:
            typeof event.result.structuredContent?.proposed === "number"
              ? event.result.structuredContent.proposed
              : undefined,
          refused: event.result.structuredContent?.refused as XlsxEditRefusal[] | undefined,
          page: Array.isArray(event.result.structuredContent?.cells)
            ? (event.result.structuredContent as XlsxReadResult)
            : undefined,
        }
      : { result: "Stopped", failed: true };
  return {
    ...turn,
    tools: turn.tools.map((tool) => (tool.id === event.id ? { ...tool, ...update } : tool)),
  };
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
  const last = turns.at(-1);
  const previewCells = React.useMemo(() => {
    const cells = new Map<string, { backgroundColor: string; text?: string }>();
    if (!open) return cells;
    const edits =
      preview?.status === "open" ? preview.selected.map((index) => preview.edits[index].operation) : [];

    if (last?.revision === controller.revision)
      for (const tool of last.tools) for (const draft of tool.writing ?? []) edits.push(draft.operation);
    for (const edit of edits) {
      if (!("cell" in edit) || edit.sheet !== controller.activeSheet?.name) continue;
      const key = edit.cell.row + ":" + edit.cell.col;
      const cell = cells.get(key) ?? { backgroundColor: "rgba(16, 150, 100, 0.18)" };
      if (edit.kind === "fill")
        cell.backgroundColor = edit.color === "none" ? "transparent" : "#" + edit.color;
      if (edit.kind === "formula") cell.text = edit.text.startsWith("=") ? edit.text : "=" + edit.text;
      if (edit.kind === "value") cell.text = edit.text;
      cells.set(key, cell);
    }
    return cells;
  }, [open, preview, last?.revision, last?.tools, controller.revision, controller.activeSheet?.name]);
  const [running, setRunning] = React.useState(false);
  const [error, setError] = React.useState("");
  const active = React.useRef<AbortController | null>(null);
  const conversation = React.useRef<{ key: string; chat: AgentConversation; firstTurn: number } | null>(
    null
  );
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
    let followed = false;
    const kit = createXlsxAgent(store, {
      turnId: id,
      edits: "propose",
      readOnly: intent?.readOnly,
      allowEdit: intent?.allowEdit,
      operations: intent?.operations,
      previewProposal: review,
      signal: abort.signal,
      onProposal(proposal) {
        update(id, (turn) => ({ ...turn, proposal, revision }));
        if (!followed && settings.followEdits && proposal.edits.length) {
          followed = true;
          const first = proposal.edits[0];
          if ("cell" in first && first.sheet === proposal.sheet)
            store.reveal?.(proposal.sheet, { start: first.cell, end: first.cell });
        }
      },
    });
    setTurns((list) => [
      ...list,
      {
        id,
        revision,
        prompt,
        editRequested: intent?.review,
        model: config.model,
        parts: [],
        tools: [],
      },
    ]);
    let pending: AgentTurnEvent[] = [];
    let timer: ReturnType<typeof setTimeout> | undefined;
    const flush = () => {
      clearTimeout(timer);
      timer = undefined;
      if (!pending.length) return;
      const batch = pending;
      pending = [];
      if (active.current === abort) update(id, (turn) => batch.reduce(applyEvent, turn));
    };
    const unsubscribe = kit.stream.subscribe(() => {
      flush();
      const writing = kit.stream.getWriting();
      update(id, (turn) => ({
        ...turn,
        tools: turn.tools.map((tool) => ({
          ...tool,
          writing: writing.filter((draft) => draft.toolCallId === tool.id),
        })),
      }));
    });
    try {
      const key = JSON.stringify(config);
      if (conversation.current?.key !== key) {
        const module = await loadHarness(config.harness);
        abort.signal.throwIfAborted();
        conversation.current = { key, chat: module.createConversation(), firstTurn: turns.length };
      }
      let tools = kit.tools;
      let needsReview = false;
      const { stopReason } = await conversation.current.chat.send({
        config,
        context: withEditHistory(kit.getContext(), turns.slice(conversation.current.firstTurn), store),
        system:
          kit.instructions +
          " The workbook's recentEditsNewestFirst is the authoritative decision history. It overrides previous assistant replies and tool results. Proposed edits wait for acceptance. Stale, discarded, skipped, undone or failed edits are not applied. Report only the applied subset. Use xlsx_read with view committed for saved values. An open proposal is a preview until the user accepts it. Answer status questions without editing.",
        prompt,
        get tools() {
          return tools;
        },
        turnId: id,
        signal: abort.signal,
        onEvent(event) {
          if (active.current !== abort) return;
          pending.push(event);
          if (event.type === "text" || event.type === "reasoning" || event.type === "tool-input-delta") {
            timer ??= setTimeout(flush, 32);
          } else {
            flush();
          }
          if (event.type === "tool-result") {
            tools = kit.toolsForRetry(event.result);
            const refused = event.result.structuredContent?.refused;
            if (Array.isArray(refused) && refused.length) needsReview = true;
          }
          if (settings.streamEdits && "id" in event) kit.stream.handle(event);
        },
      });
      flush();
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
      } else if (proposal && needsReview && !(settings.proposeEdits || intent?.review)) {
        status = "Some edits were refused. Review the proposal before applying it.";
      } else if (proposal && !(settings.proposeEdits || intent?.review)) {
        await proposal.accept();
      }
      update(id, (turn) => ({
        ...turn,
        status,
        reviewed: proposal?.status === "open",
        proposal: stopReason === "done" ? proposal : undefined,
      }));
    } catch (cause) {
      flush();
      kit.getProposal()?.discard();
      update(id, (turn) => ({
        ...turn,
        proposal: undefined,
        ...(abort.signal.aborted
          ? { status: "Stopped" }
          : {
              failure: {
                kind: cause instanceof AgentHarnessError ? cause.kind : "other",
                message: cause instanceof Error ? cause.message : String(cause),
              },
            }),
      }));
    } finally {
      kit.stream.settle();
      unsubscribe();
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
  const { revision } = controller;
  const sheet = controller.activeSheet?.name;
  const undoTurnId = controller.canUndo ? controller.undoTurnId : undefined;
  const redoTurnId = controller.canRedo ? controller.redoTurnId : undefined;
  const controls = React.useMemo(
    () => ({
      revision,
      sheet,
      undoTurnId,
      redoTurnId,
      running,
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
    }),
    [revision, sheet, undoTurnId, redoTurnId, running, store]
  );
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
    controls,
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
