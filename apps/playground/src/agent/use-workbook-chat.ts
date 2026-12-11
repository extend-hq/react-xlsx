import * as React from "react";
import { createXlsxAgent, getXlsxEditorStore, type XlsxProposal } from "@extend-ai/react-xlsx/agent";
import type { XlsxViewerController } from "@extend-ai/react-xlsx";
import { loadHarness } from "./harness";
import { loadSettings, modelConfig, saveSettings, type AgentKeys, type AgentSettings } from "./settings";
import type { AgentConversation, AgentTurnEvent } from "./types";

import type { WorkbookRequest } from "./actions";

interface ToolActivity {
  id: string;
  name: string;
  input?: unknown;
  result?: string;
  failed?: boolean;
}

interface Turn {
  id: string;
  prompt: string;
  text: string;
  reasoning: string;
  tools: ToolActivity[];
  status?: string;
  proposal?: XlsxProposal;
}

function applyEvent(turn: Turn, event: AgentTurnEvent): Turn {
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
      ? { result: event.result.content.map((part) => part.text).join("\n"), failed: !!event.result.isError }
      : { result: "Stopped", failed: true };
  return { ...turn, tools: turn.tools.map((tool) => (tool.id === event.id ? { ...tool, ...update } : tool)) };
}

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
  const [running, setRunning] = React.useState(false);
  const [error, setError] = React.useState("");
  const active = React.useRef<AbortController | null>(null);
  const conversation = React.useRef<{ key: string; chat: AgentConversation } | null>(null);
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
  }, [reset, source, controller.workbook]);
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
    const kit = createXlsxAgent(store, {
      turnId: id,
      edits: "propose",
      readOnly: intent?.readOnly,
      allowEdit: intent?.allowEdit,
      signal: abort.signal,
    });
    setTurns((list) => [...list, { id, prompt, text: "", reasoning: "", tools: [] }]);
    try {
      const key = JSON.stringify(config);
      if (conversation.current?.key !== key) {
        const module = await loadHarness(config.harness);
        abort.signal.throwIfAborted();
        conversation.current = { key, chat: module.createConversation() };
      }
      const { stopReason } = await conversation.current.chat.send({
        config,
        context: kit.getContext(),
        system: kit.instructions,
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
      } else if (proposal && !(settings.proposeEdits || intent?.review)) {
        const count = proposal.edits.length;
        proposal.accept();
        status = `Applied ${count} cell edit${count === 1 ? "" : "s"}. Undo is available in the workbook.`;
      }
      update(id, (turn) => ({ ...turn, status, proposal: kit.getProposal() }));
    } catch (cause) {
      kit.getProposal()?.discard();
      update(id, (turn) => ({
        ...turn,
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
  function decide(turn: Turn, accept: boolean) {
    if (!turn.proposal) return;
    try {
      if (accept) turn.proposal.accept();
      else turn.proposal.discard();
      update(turn.id, (current) => ({
        ...current,
        proposal: undefined,
        status: accept ? "Changes applied" : "Changes discarded",
      }));
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : String(cause));
    }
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
    decide,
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
