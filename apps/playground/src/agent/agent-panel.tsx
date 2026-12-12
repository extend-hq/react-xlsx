import { Glass } from "@/skins/glass";
import { AgentSymbol } from "@/skins/agent-symbol";
import { cn } from "@/lib/utils";
import * as React from "react";
import {
  ArrowLeft,
  ArrowUp,
  Check,
  ChevronsUpDown,
  PencilLine,
  Settings2,
  Square,
  SquareDashed,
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
import { parseXlsxRange } from "@extend-ai/react-xlsx";
import { editOutcome } from "./outcomes";
import { ProposalCard } from "./proposal-card";

const BRAND_BUTTON =
  "border-brand bg-brand text-brand-foreground shadow-brand/24 hover:bg-brand/90 data-pressed:bg-brand/90";

const activities = {
  xlsx_inspect: ["Inspect workbook", "CheckingSomething"],
  xlsx_select: ["Select cells", "Searching"],
  xlsx_read: ["Read cells", "CheckingSomething"],
  xlsx_find: ["Find cells", "Searching"],
  xlsx_edit: ["Edit workbook", "Writing"],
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
  }, [chat.settingsOpen, chat.request]);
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
            className="-ms-1.5"
            size="icon-sm"
            variant="ghost"
            onClick={() => chat.setSettingsOpen(false)}
          >
            <ArrowLeft />
          </Button>
        ) : (
          <AgentSymbol active={running}>
            <img alt="" src={clippyImage} className="size-5 shrink-0 object-contain" />
          </AgentSymbol>
        )}
        <h2 className="text-[13px] font-semibold">
          {chat.settingsOpen ? "Assistant settings" : "Assistant"}
        </h2>
        {!chat.settingsOpen && (
          <span className="min-w-0 truncate text-xs text-muted-foreground">
            {harnessInfo(settings.harness).label}
          </span>
        )}
        <div className="ms-auto flex shrink-0 gap-0.5">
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
                        <Glass kind="button" />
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
                  <Button size="sm" className={BRAND_BUTTON} onClick={openSettings}>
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
                const outcome = editOutcome(turn, chat.revision);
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
                      const input = tool.input as
                        | {
                            range?: string;
                            query?: string;
                            ops?: unknown[];
                            name?: string;
                            action?: string;
                            sheet?: string;
                          }
                        | undefined;
                      const detail = Array.isArray(input?.ops)
                        ? input.ops.length + (input.ops.length === 1 ? " edit" : " edits")
                        : input?.query ??
                          [input?.action, input?.name ?? input?.range ?? input?.sheet]
                            .filter(Boolean)
                            .join(" · ");
                      return (
                        <div key={tool.id} className="rounded-md border px-2 py-1.5 text-xs">
                          <details>
                            <summary className="flex cursor-pointer items-center gap-2">
                              <ClippyToolIcon
                                animation={animation}
                                active={working && tool.result === undefined}
                                justFinished={false}
                                icon={<Check className="size-3" />}
                              />
                              {label}
                              {typeof detail === "string" && (
                                <span className="truncate text-muted-foreground">{detail}</span>
                              )}
                              {tool.failed && " · Failed"}
                              <ChevronsUpDown className="ms-auto size-3 text-muted-foreground" />
                            </summary>
                            <pre className="mt-2 max-h-48 overflow-auto whitespace-pre-wrap break-all">
                              {JSON.stringify(tool.input, null, 2)}
                              {"\n"}
                              {tool.result}
                            </pre>
                          </details>
                          {!!tool.writing?.length && (
                            <div role="status" className="mt-1.5 space-y-1 border-t pt-1.5">
                              <p className="text-muted-foreground">Writing preview</p>
                              {tool.writing.slice(-4).map(({ label, after }, index) => (
                                <div key={index} className="flex gap-2">
                                  <span className="shrink-0 font-medium text-brand">{label}</span>
                                  <span className="truncate font-mono">{after}</span>
                                </div>
                              ))}
                            </div>
                          )}
                          {tool.refused?.map(({ index, op, reason }) => (
                            <p key={index} className="mt-1.5 break-words text-destructive">
                              Skipped {op ?? "edit"} · {reason}
                            </p>
                          ))}
                          {tool.page?.view === "proposed" && (
                            <p className="mt-1 text-muted-foreground">Read from proposal</p>
                          )}
                          {tool.page && tool.name === "xlsx_find" && (
                            <div className="mt-1.5 space-y-1 border-t pt-1.5">
                              <p className="truncate text-muted-foreground">
                                {tool.page.sheet}!{tool.page.range} · {tool.page.cells.length}{" "}
                                {tool.page.cells.length === 1 ? "match" : "matches"}
                                {tool.page.nextOffset || tool.page.offset > 0 ? " on this page" : ""}
                              </p>
                              <div className="max-h-32 overflow-y-auto">
                                {tool.page.cells.map(({ address, value, formula }) => (
                                  <button
                                    key={address}
                                    type="button"
                                    className="flex w-full items-center gap-2 rounded px-1 py-1 text-left hover:bg-muted"
                                    onClick={() => {
                                      const parsed = parseXlsxRange(address);
                                      if (parsed && tool.page)
                                        chat.reveal(tool.page.sheet, parsed.range.start);
                                    }}
                                  >
                                    <span className="font-medium text-brand">{address}</span>
                                    <span className="truncate">{value || formula}</span>
                                  </button>
                                ))}
                              </div>
                            </div>
                          )}
                        </div>
                      );
                    })}
                    {!outcome && turn.text && <Markdown text={turn.text} />}
                    {!working && outcome === "not applied" && !turn.status && (
                      <p role="status" className="text-xs text-muted-foreground">
                        No changes applied.
                      </p>
                    )}
                    {working && !turn.text && !turn.tools.length && <ClippySprite animation="Thinking" />}
                    {turn.status && (
                      <p role="status" className="text-xs text-muted-foreground">
                        {turn.status}
                      </p>
                    )}
                    {turn.proposal && (
                      <MessageContent className="w-full">
                        <ProposalCard
                          undone={turn.undone}
                          proposal={turn.proposal}
                          revision={turn.revision}
                          id={turn.id}
                          chat={chat}
                          readOnly={readOnly}
                        />
                      </MessageContent>
                    )}
                    {turn.usage && !working && (
                      <div className="text-[11px] text-muted-foreground">
                        {turn.model} · {turn.usage.inputTokens.toLocaleString()} input ·{" "}
                        {turn.usage.outputTokens.toLocaleString()} output tokens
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
            <InputGroup className="rounded-xl **:[textarea]:min-h-10 **:[textarea]:max-sm:min-h-10">
              <InputGroupTextarea
                ref={composer}
                aria-label="Message the assistant"
                className="max-h-44 overflow-y-auto text-[13px] leading-relaxed [scrollbar-width:thin]"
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
              <InputGroupAddon align="block-end" className="gap-1.5 pt-0.5">
                <button
                  className={cn(
                    "flex h-6 min-w-0 max-w-[46%] items-center gap-1 rounded-md px-1.5 text-xs outline-none transition-colors hover:bg-accent focus-visible:ring-2 focus-visible:ring-ring",
                    ready ? "text-muted-foreground hover:text-foreground" : "text-brand"
                  )}
                  onClick={openSettings}
                  title="Harness, model and key"
                  type="button"
                >
                  <Glass kind="button" />
                  <Settings2 aria-hidden="true" className="size-3.5! shrink-0" />
                  <span className="truncate">
                    {ready
                      ? modelLabel(settings.provider, settings.models[settings.provider])
                      : "Set up a model"}
                  </span>
                </button>
                {!readOnly && (
                  <button
                    aria-label="Propose edits"
                    aria-pressed={settings.proposeEdits}
                    className={cn(
                      "flex h-6 shrink-0 items-center gap-1 rounded-md px-1.5 text-xs outline-none hover:bg-accent focus-visible:ring-2 focus-visible:ring-ring",
                      settings.proposeEdits ? "bg-brand/10 text-brand" : "text-muted-foreground"
                    )}
                    onClick={() => chat.changeSettings({ ...settings, proposeEdits: !settings.proposeEdits })}
                    title="Review suggested changes before applying them"
                    type="button"
                  >
                    <Glass kind="button" />
                    <PencilLine aria-hidden="true" className="size-3.5!" />
                    Propose edits
                  </button>
                )}
                {selection ? (
                  <span
                    className="flex h-6 min-w-0 items-center gap-1 rounded-md bg-brand/8 px-1.5 text-foreground/80 text-xs dark:bg-brand/16"
                    title={selection}
                  >
                    <SquareDashed aria-hidden="true" className="size-3.5! shrink-0 text-brand" />
                    <span className="truncate">{selection}</span>
                  </span>
                ) : null}
                <div className="ms-auto flex shrink-0">
                  {running ? (
                    <Button
                      aria-label="Stop"
                      className="rounded-full"
                      type="button"
                      onClick={chat.stop}
                      size="icon-sm"
                      variant="outline"
                    >
                      <Square aria-hidden="true" className="size-3! fill-current" />
                    </Button>
                  ) : (
                    <Button
                      aria-label="Send"
                      className={cn("rounded-full", BRAND_BUTTON)}
                      disabled={!available || !chat.draft.trim()}
                      size="icon-sm"
                      type="submit"
                    >
                      <ArrowUp aria-hidden="true" />
                    </Button>
                  )}
                </div>
              </InputGroupAddon>
            </InputGroup>
          </form>
        </>
      )}
    </aside>
  );
}
