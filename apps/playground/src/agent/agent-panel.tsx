import { AgentSymbol } from "@/skins/agent-symbol";
import { Glass } from "@/skins/glass";
import * as React from "react";
import {
  AlertCircleIcon,
  ArrowLeft02Icon,
  ArrowRight01Icon,
  ArrowUp02Icon,
  BrainIcon,
  Cancel01Icon,
  Edit02Icon,
  File01Icon,
  PencilEdit02Icon,
  PencilIcon,
  Search01Icon,
  SlidersHorizontalIcon,
  StopIcon,
  Target01Icon,
  TextSelectionIcon,
  Wrench01Icon,
} from "@hugeicons/core-free-icons";
import { HugeiconsIcon } from "@hugeicons/react";
import { Bubble, BubbleContent } from "@/components/ui/bubble";
import { Button } from "@/components/ui/button";
import { Collapsible, CollapsiblePanel, CollapsibleTrigger } from "@/components/ui/collapsible";
import { InputGroup, InputGroupAddon, InputGroupTextarea } from "@/components/ui/input-group";
import { Marker, MarkerContent, MarkerIcon } from "@/components/ui/marker";
import { Message, MessageContent } from "@/components/ui/message";
import {
  MessageScroller,
  MessageScrollerButton,
  MessageScrollerContent,
  MessageScrollerItem,
  MessageScrollerProvider,
  MessageScrollerViewport,
} from "@/components/ui/message-scroller";
import { Tooltip, TooltipPopup, TooltipTrigger } from "@/components/ui/tooltip";
import { cn } from "@/lib/utils";
import { AgentSettingsView } from "./agent-settings";
import { ClippySprite, ClippyToolIcon, type ClippyAnimation } from "./clippy-tool-icon";
import { Markdown } from "./markdown";
import { harnessInfo, modelLabel, PROVIDERS } from "./settings";
import type { WorkbookChat, ToolActivity, Turn } from "./use-workbook-chat";
import clippyImage from "./clippy.webp";
import "./clippy-motion.css";
import { parseXlsxRange } from "@extend-ai/react-xlsx";
import { editOutcome } from "./outcomes";
import { ProposalCard } from "./proposal-card";

const BRAND_BUTTON =
  "border-brand bg-brand text-brand-foreground shadow-brand/24 hover:bg-brand/90 data-pressed:bg-brand/90";

function formatTokens(count: number): string {
  return count >= 10_000
    ? `${Math.round(count / 1000)}k`
    : count >= 1000
    ? `${(count / 1000).toFixed(1)}k`
    : String(count);
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

function plural(count: number, one: string, many = `${one}s`): string {
  return `${count} ${count === 1 ? one : many}`;
}

function ReasoningRow({ part }: { part: { done: boolean; text: string } }): React.ReactElement {
  return (
    <Collapsible>
      <CollapsibleTrigger className="group/row flex max-w-full items-center gap-2 rounded-sm text-[13px] text-muted-foreground outline-none hover:text-foreground focus-visible:ring-2 focus-visible:ring-ring">
        {part.done ? (
          <MarkerIcon className="flex h-5 w-7 items-center justify-center">
            <HugeiconsIcon icon={BrainIcon} aria-hidden="true" />
          </MarkerIcon>
        ) : (
          <ClippySprite animation="Thinking" />
        )}
        <span className={cn("truncate", !part.done && "shimmer")}>
          {part.done ? "Thought about it" : "Thinking…"}
        </span>
        <HugeiconsIcon
          icon={ArrowRight01Icon}
          aria-hidden="true"
          className="size-3.5 shrink-0 opacity-70 transition-transform group-data-panel-open/row:rotate-90"
        />
      </CollapsibleTrigger>
      <CollapsiblePanel>
        <div className="mt-1.5 ms-2 whitespace-pre-wrap border-s-2 ps-3.5 text-muted-foreground text-xs leading-relaxed">
          {part.text}
        </div>
      </CollapsiblePanel>
    </Collapsible>
  );
}

function prettyJson(value: unknown): string {
  try {
    return JSON.stringify(value, null, 2) ?? "";
  } catch {
    return String(value);
  }
}

function ToolDetail({ label, text }: { label: string; text: string }): React.ReactElement {
  return (
    <div className="min-w-0">
      <div className="mb-1 font-medium text-[11px] text-muted-foreground">{label}</div>
      <pre className="max-h-48 overflow-auto whitespace-pre-wrap rounded-md border bg-muted/60 px-2 py-1.5 font-mono text-[11px] leading-relaxed wrap-anywhere [scrollbar-width:thin]">
        {text || "…"}
      </pre>
    </div>
  );
}

function HeaderButton({
  label,
  children,
  ...props
}: React.ComponentProps<typeof Button> & {
  label: string;
}): React.ReactElement {
  return (
    <Tooltip>
      <TooltipTrigger render={<Button aria-label={label} size="icon-sm" variant="ghost" {...props} />}>
        {children}
      </TooltipTrigger>
      <TooltipPopup side="bottom">{label}</TooltipPopup>
    </Tooltip>
  );
}

const SUGGESTIONS = [
  "Explain the selected cells",
  "Summarize this worksheet",
  "Find any formula errors",
  "Highlight the largest value in my selection",
];

const activities: Partial<Record<string, [string, string, ClippyAnimation, typeof File01Icon]>> = {
  xlsx_inspect: ["Inspecting workbook", "Inspected workbook", "CheckingSomething", File01Icon],
  xlsx_select: ["Selecting cells", "Selected cells", "Searching", Target01Icon],
  xlsx_read: ["Reading cells", "Read cells", "CheckingSomething", File01Icon],
  xlsx_find: ["Finding cells", "Found cells", "Searching", Search01Icon],
  xlsx_edit: ["Editing workbook", "Workbook edit", "Writing", PencilIcon],
};

const ToolRow = React.memo(function ToolRow({
  tool,
  working,
  applied,
  latest,
  chat,
}: {
  tool: ToolActivity;
  working: boolean;
  applied: boolean;
  latest: boolean;
  chat: WorkbookChat["controls"];
}) {
  const input = isRecord(tool.input) ? tool.input : {};
  const active = working && tool.result === undefined;
  const [doing, done, animation, icon] = activities[tool.name] ?? [
    "Working",
    tool.name,
    undefined,
    Wrench01Icon,
  ];
  const details =
    input.query ?? [input.action, input.name ?? input.range ?? input.sheet].filter(Boolean).join(" · ");
  let label = active ? doing : done;
  if (active && tool.writing?.length) label = "Writing in the workbook";
  if (!active && tool.name === "xlsx_edit" && tool.proposed) {
    label = applied ? "Made " + plural(tool.proposed, "edit") : "Proposed " + plural(tool.proposed, "edit");
  }
  if (tool.failed) label = tool.result === "Stopped" ? "Stopped" : "Tool failed";
  const target = tool.writing?.at(-1)?.operation;
  const location = target && "cell" in target ? target : undefined;
  const inputText = tool.input === undefined ? tool.inputText : prettyJson(tool.input);
  const resultText = tool.result;
  const glyph = <HugeiconsIcon icon={tool.failed ? AlertCircleIcon : icon} aria-hidden="true" />;
  const page = tool.page;
  return (
    <div className="min-w-0">
      <Collapsible>
        <Marker className={cn("text-[13px]", tool.failed && "text-destructive-foreground")}>
          <CollapsibleTrigger className="group/row flex min-w-0 items-center gap-2 rounded-sm text-left outline-none hover:text-foreground focus-visible:ring-2 focus-visible:ring-ring">
            {animation ? (
              <ClippyToolIcon
                animation={animation}
                active={active}
                justFinished={latest && !tool.failed && tool.result !== undefined}
                icon={glyph}
              />
            ) : active ? (
              <ClippySprite animation="Processing" />
            ) : (
              <MarkerIcon className="flex h-5 w-7 items-center justify-center">{glyph}</MarkerIcon>
            )}
            <MarkerContent className={cn("truncate", active && "shimmer")}>
              {details && typeof details === "string" ? label + " · " + details : label}
            </MarkerContent>
            <HugeiconsIcon
              icon={ArrowRight01Icon}
              aria-hidden="true"
              className="size-3.5! shrink-0 opacity-70 transition-transform group-data-panel-open/row:rotate-90"
            />
          </CollapsibleTrigger>
          {location && (
            <Button
              className="ms-auto h-6 shrink-0 px-1.5 text-xs sm:h-6"
              size="xs"
              variant="ghost"
              onClick={() => chat.reveal(location.sheet ?? chat.sheet ?? "", location.cell)}
            >
              <HugeiconsIcon icon={Target01Icon} aria-hidden="true" />
              Show
            </Button>
          )}
        </Marker>
        <CollapsiblePanel>
          <div className="mt-2 ms-2 flex flex-col gap-2 border-s-2 ps-3.5">
            <ToolDetail label={tool.name + " input"} text={inputText} />
            {resultText ? <ToolDetail label="Result" text={resultText} /> : null}
          </div>
        </CollapsiblePanel>
      </Collapsible>
      {!!tool.writing?.length && (
        <div role="status" className="mt-1.5 ms-2 space-y-1 border-s-2 ps-3.5 text-xs">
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
        <p key={index} className="mt-1.5 break-words text-xs text-destructive-foreground">
          Skipped {op ?? "edit"} · {reason}
        </p>
      ))}
      {page?.view === "proposed" && (
        <p className="mt-1 text-xs text-muted-foreground">Read from proposal</p>
      )}
      {page && tool.name === "xlsx_find" && (
        <div className="mt-1.5 space-y-1 border-t pt-1.5 text-xs">
          <p className="truncate text-muted-foreground">
            {page.sheet}!{page.range} · {page.cells.length} {page.cells.length === 1 ? "match" : "matches"}
            {page.nextOffset || page.offset > 0 ? " on this page" : ""}
          </p>
          <div className="max-h-32 overflow-y-auto">
            {page.cells.map(({ address, value, formula }) => (
              <button
                key={address}
                type="button"
                className="flex w-full items-center gap-2 rounded px-1 py-1 text-left text-xs hover:bg-muted"
                onClick={() => {
                  const parsed = parseXlsxRange(address);
                  if (parsed && page) chat.reveal(page.sheet, parsed.range.start);
                }}
              >
                <Glass kind="button" />
                <span className="font-medium text-brand">{address}</span>
                <span className="truncate">{value || formula}</span>
              </button>
            ))}
          </div>
        </div>
      )}
    </div>
  );
});

const ERROR_TITLES: Record<NonNullable<Turn["failure"]>["kind"], string> = {
  auth: "The key was not accepted",
  "rate-limit": "Rate limit reached",
  "bad-request": "The provider rejected the request",
  network: "Could not reach the provider",
  provider: "The provider had a problem",
  other: "Something went wrong",
};

const noSubscription = () => () => {};
const noSnapshot = () => undefined;

const AssistantRow = React.memo(function AssistantRow({
  turn,
  chat,
  working,
  readOnly,
  onOpenSettings,
}: {
  turn: Turn;
  chat: WorkbookChat["controls"];
  working: boolean;
  readOnly: boolean;
  onOpenSettings(): void;
}) {
  const review = React.useSyncExternalStore(
    turn.proposal?.subscribe ?? noSubscription,
    turn.proposal?.getSnapshot ?? noSnapshot
  );
  const outcome = editOutcome(turn, chat.revision);
  const showReply =
    !outcome ||
    outcome === "proposed" ||
    (outcome === "applied" && review && review.acceptedIndices.length === review.edits.length);
  const last = turn.parts.at(-1);
  const waiting =
    working && (!last || (last.type === "tool" && turn.tools[last.index]?.result !== undefined));
  const settingsHelp = turn.failure?.kind === "auth" || turn.failure?.kind === "bad-request";
  return (
    <Message>
      <MessageContent className="gap-3">
        {turn.parts.map((part, index) => {
          if (part.type === "reasoning")
            return <ReasoningRow key={index} part={{ text: part.text, done: !working || part !== last }} />;
          if (part.type === "tool") {
            const tool = turn.tools[part.index]!;
            return (
              <ToolRow
                key={tool.id}
                tool={tool}
                working={working}
                applied={review?.status === "accepted" && !turn.reviewed}
                latest={working && part === last}
                chat={chat}
              />
            );
          }
          return !showReply ? null : (
            <Bubble className="max-w-full" key={index} variant="ghost">
              <BubbleContent className="w-full">
                <Markdown className="text-[13px]" text={part.text} streaming={working && part === last} />
              </BubbleContent>
            </Bubble>
          );
        })}
        {waiting ? (
          <Marker className="text-[13px]">
            <ClippySprite animation={last ? "Processing" : "Thinking"} />
            <MarkerContent className="shimmer">{last ? "Working…" : "Thinking…"}</MarkerContent>
          </Marker>
        ) : null}

        {!working && outcome === "not applied" && !turn.status && !turn.failure && (
          <p role="status" className="text-xs text-muted-foreground">
            No changes applied.
          </p>
        )}
        {turn.status && turn.status !== "Stopped" && (
          <Marker className="items-start text-xs">
            <MarkerIcon>
              <HugeiconsIcon icon={AlertCircleIcon} aria-hidden="true" className="size-3.5!" />
            </MarkerIcon>
            <MarkerContent>{turn.status}</MarkerContent>
          </Marker>
        )}
        {turn.proposal && (
          <ProposalCard
            reviewed={turn.reviewed}
            undone={turn.undone}
            proposal={turn.proposal}
            revision={turn.revision}
            id={turn.id}
            chat={chat}
            readOnly={readOnly}
          />
        )}
        {turn.failure ? (
          <div
            className="flex flex-col gap-1.5 rounded-lg border border-destructive/24 bg-destructive/6 px-3 py-2.5 text-[13px]"
            role="alert"
          >
            <div className="flex items-center gap-2 font-medium text-destructive-foreground">
              <HugeiconsIcon icon={AlertCircleIcon} aria-hidden="true" className="size-4 shrink-0" />
              {ERROR_TITLES[turn.failure.kind]}
            </div>
            <p className="wrap-anywhere text-foreground/80 text-xs leading-relaxed">
              {turn.failure.message}
            </p>
            {settingsHelp ? (
              <Button className="mt-0.5 self-start" onClick={onOpenSettings} size="xs" variant="outline">
                <HugeiconsIcon icon={SlidersHorizontalIcon} aria-hidden="true" />
                Open settings
              </Button>
            ) : null}
          </div>
        ) : null}

        {turn.status === "Stopped" ? (
          <Marker className="text-xs">
            <MarkerIcon>
              <HugeiconsIcon icon={StopIcon} aria-hidden="true" className="size-3!" />
            </MarkerIcon>
            <MarkerContent>Stopped</MarkerContent>
          </Marker>
        ) : null}

        {!working && turn.usage ? (
          <div className="text-[11px] text-muted-foreground/80 tabular-nums">
            {turn.model} · {formatTokens(turn.usage.inputTokens)} in ·{" "}
            {formatTokens(turn.usage.outputTokens)} out
          </div>
        ) : null}
      </MessageContent>
    </Message>
  );
});

const Transcript = React.memo(function Transcript({
  turns,
  chat,
  readOnly,
  onOpenSettings,
}: {
  chat: WorkbookChat["controls"];
  turns: readonly Turn[];
  readOnly: boolean;
  onOpenSettings(): void;
}) {
  return (
    <MessageScrollerProvider autoScroll={chat.running}>
      <MessageScroller>
        <MessageScrollerViewport>
          <MessageScrollerContent aria-busy={chat.running} className="gap-5 px-4 py-4" role="log">
            {turns.map((turn, index) => (
              <React.Fragment key={turn.id}>
                <MessageScrollerItem messageId={turn.id + "-prompt"} scrollAnchor>
                  <Message align="end">
                    <MessageContent>
                      <Bubble align="end" className="max-w-[88%]" variant="tinted">
                        <BubbleContent className="whitespace-pre-wrap text-[13px]">
                          {turn.prompt}
                        </BubbleContent>
                      </Bubble>
                    </MessageContent>
                  </Message>
                </MessageScrollerItem>
                <MessageScrollerItem messageId={turn.id}>
                  <AssistantRow
                    turn={turn}
                    chat={chat}
                    readOnly={readOnly}
                    onOpenSettings={onOpenSettings}
                    working={chat.running && index === turns.length - 1}
                  />
                </MessageScrollerItem>
              </React.Fragment>
            ))}
          </MessageScrollerContent>
        </MessageScrollerViewport>
        <MessageScrollerButton />
      </MessageScroller>
    </MessageScrollerProvider>
  );
});

function EmptyState({
  ready,
  providerLabel,
  available,
  pending,
  onSuggest,
  onOpenSettings,
}: {
  ready: boolean;
  available: boolean;
  pending: boolean;
  providerLabel: string;
  onSuggest(prompt: string): void;
  onOpenSettings(): void;
}): React.ReactElement {
  return (
    <div className="flex min-h-0 flex-1 flex-col items-center justify-center gap-5 overflow-y-auto px-6 py-8 text-center">
      <ClippySprite animation="IdleEyeBrowRaise" large />
      <div className="flex max-w-72 flex-col gap-1.5">
        <p className="text-balance font-semibold text-[15px]">Work on this workbook with an assistant</p>
        <p className="text-pretty text-[13px] text-muted-foreground leading-relaxed">
          It reads the workbook and edits it in place. Each turn is one step you can undo.
        </p>
      </div>
      {ready ? (
        !pending && (
          <div className="flex w-full max-w-80 flex-col gap-1.5">
            {SUGGESTIONS.map((suggestion) => (
              <button
                className="rounded-lg border bg-background px-3 py-2 text-left text-[13px] shadow-xs/5 outline-none transition-colors hover:bg-accent focus-visible:ring-2 focus-visible:ring-ring"
                key={suggestion}
                disabled={!available}
                onClick={() => onSuggest(suggestion)}
                type="button"
              >
                <Glass kind="button" />
                {suggestion}
              </button>
            ))}
          </div>
        )
      ) : (
        <div className="flex w-full max-w-80 flex-col items-center gap-3 rounded-xl border bg-background px-4 py-4 shadow-xs/5">
          <p className="text-pretty text-[13px] text-muted-foreground leading-relaxed">
            Pick a harness and a model, then enter your {providerLabel} API key for this page session.
          </p>
          <Button className={BRAND_BUTTON} onClick={onOpenSettings} size="sm">
            Set up a model
          </Button>
        </div>
      )}
    </div>
  );
}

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
  const composer = React.useRef<HTMLTextAreaElement>(null);
  const { settings, ready, running } = chat;
  React.useEffect(() => {
    if (!chat.settingsOpen) composer.current?.focus({ preventScroll: true });
  }, [chat.settingsOpen, chat.request]);
  const { setSettingsOpen } = chat;
  const openSettings = React.useCallback(() => setSettingsOpen(true), [setSettingsOpen]);
  return (
    <aside
      id="workbook-agent"
      aria-label="Assistant"
      className="flex min-h-0 w-[400px] max-w-[45vw] shrink-0 flex-col overflow-hidden border-s bg-background max-sm:absolute max-sm:inset-y-0 max-sm:end-0 max-sm:z-20 max-sm:w-full max-sm:max-w-full"
    >
      <div className="flex h-10 shrink-0 items-center gap-1.5 border-b ps-3 pe-1.5">
        {chat.settingsOpen ? (
          <>
            <Button
              aria-label="Back to the conversation"
              className="-ms-1.5"
              onClick={() => chat.setSettingsOpen(false)}
              size="icon-sm"
              variant="ghost"
            >
              <HugeiconsIcon icon={ArrowLeft02Icon} aria-hidden="true" />
            </Button>
            <h2 className="font-semibold text-[13px]">Assistant settings</h2>
          </>
        ) : (
          <>
            <AgentSymbol active={running}>
              <img alt="" className="size-5 shrink-0 object-contain" src={clippyImage} />
            </AgentSymbol>
            <h2 className="font-semibold text-[13px]">Assistant</h2>
            <span className="min-w-0 truncate text-muted-foreground text-xs">
              {harnessInfo(settings.harness).label}
            </span>
          </>
        )}
        <div className="ms-auto flex shrink-0 gap-0.5">
          {!chat.settingsOpen ? (
            <>
              <HeaderButton
                disabled={chat.turns.length === 0}
                label="New conversation"
                onClick={() => chat.reset()}
              >
                <HugeiconsIcon icon={Edit02Icon} aria-hidden="true" />
              </HeaderButton>
              <HeaderButton label="Settings" onClick={openSettings}>
                <HugeiconsIcon icon={SlidersHorizontalIcon} aria-hidden="true" />
              </HeaderButton>
            </>
          ) : null}
          <HeaderButton label="Close" onClick={() => chat.setOpen(false)}>
            <HugeiconsIcon icon={Cancel01Icon} aria-hidden="true" />
          </HeaderButton>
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
            <EmptyState
              ready={ready}
              providerLabel={PROVIDERS[settings.provider].label}
              onSuggest={chat.submit}
              available={available}
              pending={!!chat.request}
              onOpenSettings={openSettings}
            />
          ) : (
            <div className="min-h-0 flex-1">
              <Transcript
                chat={chat.controls}
                turns={chat.turns}
                readOnly={readOnly}
                onOpenSettings={openSettings}
              />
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
                <Glass kind="button" />
                {chat.request.sheet}
                <HugeiconsIcon icon={Cancel01Icon} className="size-3" />
              </button>
            )}
            {readOnly && (
              <p className="px-1 text-[11px] text-muted-foreground">
                Read only is on. The assistant can read the workbook but cannot change it.
              </p>
            )}
            <InputGroup className="rounded-xl **:[textarea]:min-h-10 **:[textarea]:max-sm:min-h-10">
              <InputGroupTextarea
                ref={composer}
                aria-label="Message the assistant"
                className="max-h-44 overflow-y-auto text-[13px] leading-relaxed [scrollbar-width:thin]"
                placeholder={
                  !available
                    ? "Open a worksheet to chat…"
                    : readOnly
                    ? "Ask about this workbook…"
                    : "Ask for an edit, or ask about this workbook…"
                }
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
                  <HugeiconsIcon
                    icon={SlidersHorizontalIcon}
                    aria-hidden="true"
                    className="size-3.5! shrink-0"
                  />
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
                    onClick={() =>
                      chat.changeSettings({ ...settings, proposeEdits: !settings.proposeEdits })
                    }
                    title="Review suggested changes before applying them"
                    type="button"
                  >
                    <Glass kind="button" />
                    <HugeiconsIcon icon={PencilEdit02Icon} aria-hidden="true" className="size-3.5!" />
                    Propose edits
                  </button>
                )}
                {selection ? (
                  <span
                    className="flex h-6 min-w-0 items-center gap-1 rounded-md bg-brand/8 px-1.5 text-foreground/80 text-xs dark:bg-brand/16"
                    title={selection}
                  >
                    <HugeiconsIcon
                      icon={TextSelectionIcon}
                      aria-hidden="true"
                      className="size-3.5! shrink-0 text-brand"
                    />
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
                      <HugeiconsIcon icon={StopIcon} aria-hidden="true" className="size-3! fill-current" />
                    </Button>
                  ) : (
                    <Button
                      aria-label="Send"
                      className={cn("rounded-full", BRAND_BUTTON)}
                      disabled={!available || !chat.draft.trim()}
                      size="icon-sm"
                      type="submit"
                    >
                      <HugeiconsIcon icon={ArrowUp02Icon} aria-hidden="true" />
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
