import * as React from "react";
import {
  ArrowLeft,
  ArrowUp,
  Check,
  ChevronsUpDown,
  PencilLine,
  Settings2,
  Square,
  SquarePen,
  X,
} from "lucide-react";
import { Button } from "@/components/ui/button";
import { Bubble, BubbleContent } from "@/components/ui/bubble";
import { Message, MessageContent } from "@/components/ui/message";
import { InputGroup, InputGroupAddon, InputGroupTextarea } from "@/components/ui/input-group";
import { AgentSettingsView } from "./agent-settings";
import { ClippySprite, ClippyToolIcon } from "./clippy-tool-icon";
import { Markdown } from "./markdown";
import { harnessInfo, modelLabel, PROVIDERS } from "./settings";
import type { WorkbookChat } from "./use-workbook-chat";
import clippyImage from "./clippy.webp";
import "./clippy-motion.css";
import { cellAddressToA1 } from "@extend-ai/react-xlsx/agent";

const activities = {
  xlsx_read: ["Read cells", "CheckingSomething"],
  xlsx_find: ["Find cells", "Searching"],
  xlsx_edit: ["Prepare cell edits", "Writing"],
} as const;

export function AgentPanel({
  chat,
  selection,
  readOnly,
  available,
}: {
  chat: WorkbookChat;
  selection: string | null;
  readOnly: boolean;
  available: boolean;
}) {
  const end = React.useRef<HTMLDivElement>(null);
  const composer = React.useRef<HTMLTextAreaElement>(null);
  const pinned = React.useRef(true);
  const { settings, ready, running } = chat;
  React.useEffect(() => {
    if (pinned.current) end.current?.scrollIntoView({ block: "nearest" });
  }, [chat.turns]);
  React.useEffect(() => {
    if (!chat.settingsOpen) composer.current?.focus({ preventScroll: true });
  }, [chat.settingsOpen]);
  const openSettings = () => chat.setSettingsOpen(true);
  return (
    <aside
      aria-label="Assistant"
      className="flex min-h-0 w-[400px] max-w-[45vw] shrink-0 flex-col overflow-hidden border-s bg-background max-sm:absolute max-sm:inset-y-0 max-sm:end-0 max-sm:z-20 max-sm:w-full max-sm:max-w-full"
    >
      <div className="flex h-10 shrink-0 items-center gap-1.5 border-b ps-3 pe-1.5">
        {chat.settingsOpen ? (
          <Button
            aria-label="Back to the conversation"
            size="icon-sm"
            variant="ghost"
            onClick={() => chat.setSettingsOpen(false)}
          >
            <ArrowLeft />
          </Button>
        ) : (
          <img alt="" src={clippyImage} className="size-5 object-contain" />
        )}
        <h2 className="text-[13px] font-semibold">
          {chat.settingsOpen ? "Assistant settings" : "Assistant"}
        </h2>
        {!chat.settingsOpen && (
          <span className="truncate text-xs text-muted-foreground">
            {harnessInfo(settings.harness).label}
          </span>
        )}
        <div className="ms-auto flex gap-0.5">
          {!chat.settingsOpen && (
            <>
              <Button
                aria-label="New conversation"
                size="icon-sm"
                variant="ghost"
                disabled={!chat.turns.length}
                onClick={chat.reset}
              >
                <SquarePen />
              </Button>
              <Button aria-label="Settings" size="icon-sm" variant="ghost" onClick={openSettings}>
                <Settings2 />
              </Button>
            </>
          )}
          <Button aria-label="Close" size="icon-sm" variant="ghost" onClick={() => chat.setOpen(false)}>
            <X />
          </Button>
        </div>
      </div>
      {chat.settingsOpen ? (
        <AgentSettingsView
          settings={settings}
          keys={chat.keys}
          onKeyChange={(provider, key) => chat.setKeys((keys) => ({ ...keys, [provider]: key }))}
          onSettingsChange={chat.changeSettings}
          onDone={() => chat.setSettingsOpen(false)}
        />
      ) : (
        <>
          {chat.turns.length === 0 ? (
            <div className="flex min-h-0 flex-1 flex-col items-center justify-center gap-5 overflow-auto px-6 py-8 text-center">
              <ClippySprite animation="IdleEyeBrowRaise" large />
              <div className="flex max-w-72 flex-col gap-1.5">
                <h3 className="font-semibold text-[15px]">Work on this workbook with an assistant</h3>
                <p className="text-[13px] leading-relaxed text-muted-foreground">
                  Ask about a range, write a formula, or edit cells. Each turn is one step you can undo.
                </p>
              </div>
              {ready ? (
                !chat.request && (
                  <div className="flex w-full max-w-80 flex-col gap-1.5">
                    {["Explain the selected cells", "Summarize this worksheet"].map((prompt) => (
                      <button
                        key={prompt}
                        disabled={!available}
                        className="rounded-lg border px-3 py-2 text-left text-[13px] shadow-xs hover:bg-accent"
                        onClick={() => chat.submit(prompt)}
                      >
                        {prompt}
                      </button>
                    ))}
                  </div>
                )
              ) : (
                <div className="flex max-w-80 flex-col items-center gap-3 rounded-xl border px-4 py-4 text-[13px] shadow-xs">
                  <p className="text-muted-foreground">
                    Pick a harness and a model, then enter your {PROVIDERS[settings.provider].label} API key
                    for this page session.
                  </p>
                  <Button size="sm" className="bg-brand text-brand-foreground" onClick={openSettings}>
                    Set up a model
                  </Button>
                </div>
              )}
            </div>
          ) : (
            <div
              className="min-h-0 flex-1 overflow-y-auto px-3 py-4"
              role="log"
              onScroll={(event) => {
                const node = event.currentTarget;
                pinned.current = node.scrollHeight - node.scrollTop - node.clientHeight < 48;
              }}
            >
              {chat.turns.map((turn, index) => {
                const working = running && index === chat.turns.length - 1;
                return (
                  <div key={turn.id} className="mb-5 flex flex-col gap-3">
                    <Message align="end">
                      <MessageContent>
                        <Bubble align="end" className="bg-muted">
                          <BubbleContent>{turn.prompt}</BubbleContent>
                        </Bubble>
                      </MessageContent>
                    </Message>
                    {turn.reasoning && (
                      <details className="text-xs text-muted-foreground">
                        <summary>Reasoning</summary>
                        <Markdown text={turn.reasoning} />
                      </details>
                    )}
                    {turn.tools.map((tool) => {
                      const [label, animation] = activities[tool.name as keyof typeof activities] ?? [
                        tool.name,
                        "CheckingSomething",
                      ];
                      return (
                        <details key={tool.id} className="rounded-md border px-2 py-1.5 text-xs">
                          <summary className="flex cursor-pointer items-center gap-2">
                            <ClippyToolIcon
                              animation={animation}
                              active={working && tool.result === undefined}
                              justFinished={false}
                              icon={<Check className="size-3" />}
                            />
                            {label}
                            {tool.failed && " · Failed"}
                            <ChevronsUpDown className="ms-auto size-3 text-muted-foreground" />
                          </summary>
                          <pre className="mt-2 max-h-48 overflow-auto whitespace-pre-wrap break-all">
                            {JSON.stringify(tool.input, null, 2)}
                            {"\n"}
                            {tool.result}
                          </pre>
                        </details>
                      );
                    })}
                    {turn.text && <Markdown text={turn.text} />}
                    {working && !turn.text && !turn.tools.length && <ClippySprite animation="Thinking" />}
                    {turn.status && (
                      <p role="status" className="text-xs text-muted-foreground">
                        {turn.status}
                      </p>
                    )}
                    {turn.proposal && (
                      <div className="rounded-xl border p-3">
                        <p className="mb-2 text-[13px] font-semibold">
                          Proposed changes · {turn.proposal.sheet}
                        </p>
                        <ul className="mb-2 max-h-40 overflow-auto text-xs">
                          {turn.proposal.edits.map((edit, i) => (
                            <li className="break-all py-0.5 font-mono" key={i}>
                              {cellAddressToA1(edit.cell)} ·{" "}
                              {edit.kind === "fill" ? "#" + edit.color : edit.text || "(clear)"}
                            </li>
                          ))}
                        </ul>
                        <div className="flex gap-1">
                          <Button
                            size="xs"
                            disabled={readOnly || running}
                            onClick={() => chat.decide(turn, true)}
                          >
                            Keep
                          </Button>
                          <Button size="xs" variant="ghost" onClick={() => chat.decide(turn, false)}>
                            Discard
                          </Button>
                        </div>
                      </div>
                    )}
                  </div>
                );
              })}
              <div ref={end} />
            </div>
          )}
          {chat.error && (
            <p role="alert" className="px-4 py-1 text-xs text-destructive">
              {chat.error}
            </p>
          )}
          <form
            className="flex shrink-0 flex-col gap-1.5 px-3 pt-1 pb-3"
            onSubmit={(event) => {
              event.preventDefault();
              chat.submit();
            }}
          >
            {chat.request && (
              <button
                type="button"
                className="flex w-fit items-center gap-1 rounded bg-muted px-2 py-1 text-xs"
                onClick={chat.clearRequest}
                aria-label="Clear worksheet action"
              >
                {chat.request.sheet}
                <X className="size-3" />
              </button>
            )}
            {readOnly && <p className="px-1 text-[11px] text-muted-foreground">Read only is on.</p>}
            <InputGroup className="rounded-xl">
              <InputGroupTextarea
                ref={composer}
                aria-label="Message the assistant"
                className="max-h-44 min-h-10 text-[13px]"
                placeholder={available ? "Ask about this workbook…" : "Open a worksheet to chat…"}
                rows={1}
                value={chat.draft}
                onChange={(event) => chat.setDraft(event.target.value)}
                onKeyDown={(event) => {
                  if (event.key === "Enter" && !event.shiftKey && !event.nativeEvent.isComposing) {
                    event.preventDefault();
                    if (available) chat.submit();
                  }
                }}
              />
              <InputGroupAddon align="block-end" className="gap-1">
                <button
                  type="button"
                  onClick={openSettings}
                  className="flex min-w-0 items-center gap-1 truncate text-xs"
                >
                  <Settings2 className="size-3.5 shrink-0" />
                  <span className="truncate">
                    {ready
                      ? modelLabel(settings.provider, settings.models[settings.provider])
                      : "Set up a model"}
                  </span>
                </button>
                {!readOnly && (
                  <button
                    type="button"
                    aria-pressed={settings.proposeEdits}
                    onClick={() => chat.changeSettings({ ...settings, proposeEdits: !settings.proposeEdits })}
                    className="flex shrink-0 items-center gap-1 rounded px-1 text-xs aria-pressed:bg-brand/10 aria-pressed:text-brand"
                  >
                    <PencilLine className="size-3.5" />
                    Propose edits
                  </button>
                )}
                {selection && (
                  <span className="truncate text-xs text-muted-foreground" title={selection}>
                    {selection}
                  </span>
                )}
                {running ? (
                  <Button
                    type="button"
                    aria-label="Stop"
                    size="icon-sm"
                    variant="outline"
                    className="ms-auto rounded-full"
                    onClick={chat.stop}
                  >
                    <Square />
                  </Button>
                ) : (
                  <Button
                    aria-label="Send"
                    size="icon-sm"
                    type="submit"
                    className="ms-auto rounded-full bg-brand text-brand-foreground"
                    disabled={!available || !chat.draft.trim()}
                  >
                    <ArrowUp />
                  </Button>
                )}
              </InputGroupAddon>
            </InputGroup>
          </form>
        </>
      )}
    </aside>
  );
}
