import * as React from "react";
import { HugeiconsIcon } from "@hugeicons/react";
import { ArrowRight01Icon, PencilIcon, UndoIcon, RedoIcon } from "@hugeicons/core-free-icons";
import { Glass } from "@/skins/glass";
import { cn } from "@/lib/utils";
import { XlsxProposalReview } from "@extend-ai/react-xlsx";
import type { XlsxProposal, XlsxProposalEdit } from "@extend-ai/react-xlsx/agent";
import { Collapsible, CollapsiblePanel, CollapsibleTrigger } from "@/components/ui/collapsible";
import { Checkbox } from "@/components/ui/checkbox";
import { Button } from "@/components/ui/button";
import type { WorkbookChat } from "./use-workbook-chat";

function Sample({ value, fill }: { value: string; fill: boolean }) {
  return (
    <span title={value} className="inline-flex max-w-full min-w-0 items-center gap-1">
      {fill && value && (
        <span className="size-3 shrink-0 rounded-sm border" style={{ backgroundColor: "#" + value }} />
      )}
      <span className="min-w-0 whitespace-pre-wrap wrap-anywhere">
        {value || (fill ? "No fill" : "Blank")}
      </span>
    </span>
  );
}

export function ProposalCard({
  chat,
  proposal,
  id,
  revision,
  readOnly,
  undone,
  reviewed,
}: {
  chat: WorkbookChat["controls"];
  proposal: XlsxProposal;
  id: string;
  revision?: number;
  readOnly: boolean;
  undone?: boolean;
  reviewed?: boolean;
}) {
  const [expanded, setExpanded] = React.useState(false);
  const stale = revision !== chat.revision;
  const otherSheet = chat.sheet !== proposal.sheet;
  function reveal(edit: XlsxProposalEdit) {
    const { operation } = edit;
    if (!("cell" in operation)) return;
    const sheet = operation.sheet ?? proposal.sheet;
    if (sheet === chat.sheet) return () => chat.reveal(sheet, operation.cell);
  }
  return (
    <XlsxProposalReview
      proposal={proposal}
      readOnly={readOnly || chat.running || stale || otherSheet}
      renderReview={(review) => {
        const { edits, selected, acceptedIndices, status, applying } = review;
        const total = edits.length;
        if (status === "discarded")
          return (
            <p role="status" className="text-xs text-muted-foreground">
              {total === 1 ? "Rejected edit" : `Rejected ${total} edits`}
            </p>
          );
        if (status === "accepted") {
          const count = acceptedIndices.length;
          const visible = expanded ? acceptedIndices : acceptedIndices.slice(0, 5);
          const canUndo = chat.undoTurnId === id;
          const canRedo = chat.redoTurnId === id;
          const changes = (
            <div
              data-slot="changes-card"
              className="overflow-hidden rounded-lg border bg-background shadow-xs/5"
            >
              <div className="flex h-8 items-center gap-2 border-b bg-muted/40 ps-2.5 pe-1">
                <span className="font-medium text-xs" role="status">
                  {undone
                    ? "Changes undone"
                    : count + (count === 1 ? " change" : " changes") + " in the workbook"}
                </span>
                {(canUndo || canRedo) && !readOnly && !chat.running && (
                  <Button
                    className="ms-auto h-6 px-1.5 text-xs sm:h-6"
                    size="xs"
                    variant="ghost"
                    onClick={() => (canUndo ? chat.undoTurn(id) : chat.redoTurn(id))}
                  >
                    <HugeiconsIcon icon={canUndo ? UndoIcon : RedoIcon} aria-hidden="true" />
                    {canUndo ? "Undo" : "Redo"}
                  </Button>
                )}
              </div>
              <ul className="py-1">
                {visible.map((index) => {
                  const edit = edits[index]!;
                  const show = undone ? undefined : reveal(edit);
                  const detail = [edit.label, edit.before, edit.after]
                    .filter((v) => v !== undefined)
                    .join(" · ");
                  return (
                    <li key={index}>
                      <button
                        type="button"
                        className={cn(
                          "flex w-full items-center gap-2 px-2.5 py-1 text-left text-xs outline-none",
                          show ? "hover:bg-accent focus-visible:bg-accent" : "cursor-default"
                        )}
                        disabled={!show}
                        onClick={show}
                        title={detail}
                      >
                        <Glass kind="button" />
                        <span className="flex size-4 shrink-0 items-center justify-center rounded-sm bg-brand/10 text-brand">
                          <HugeiconsIcon
                            icon={PencilIcon}
                            aria-hidden="true"
                            className="size-3"
                            strokeWidth={2.5}
                          />
                        </span>
                        <span
                          className={cn(
                            "min-w-0 flex-1 truncate",
                            undone && "text-muted-foreground line-through"
                          )}
                        >
                          {edit.label} · {edit.after || "Blank"}
                        </span>
                      </button>
                    </li>
                  );
                })}
              </ul>
              {count > 5 && (
                <button
                  type="button"
                  aria-expanded={expanded}
                  onClick={() => setExpanded(!expanded)}
                  className="w-full border-t px-2.5 py-1 text-left text-muted-foreground text-xs outline-none hover:bg-accent hover:text-foreground focus-visible:bg-accent"
                >
                  <Glass kind="button" />
                  {expanded ? "Show fewer" : "Show all " + count}
                </button>
              )}
            </div>
          );
          if (!reviewed) return changes;
          const decision = undone
            ? "Changes undone"
            : count !== total
            ? `Accepted ${count} of ${total} edits`
            : total === 1
            ? "Accepted edit"
            : `Accepted ${total} edits`;
          return (
            <Collapsible>
              <CollapsibleTrigger
                aria-label={decision}
                className="group/row flex items-center gap-1.5 rounded-sm text-xs text-muted-foreground outline-none hover:text-foreground focus-visible:ring-2 focus-visible:ring-ring"
              >
                <span aria-live="polite">{decision}</span>
                <HugeiconsIcon
                  icon={ArrowRight01Icon}
                  aria-hidden="true"
                  className="size-3.5! opacity-70 transition-transform group-data-panel-open/row:rotate-90"
                />
              </CollapsibleTrigger>
              <CollapsiblePanel>
                <div className="pt-2">{changes}</div>
              </CollapsiblePanel>
            </Collapsible>
          );
        }
        const all = selected.length === total;
        const blocked = chat.running || applying || stale || otherSheet || readOnly;
        return (
          <section
            aria-label="Proposed edits"
            className="min-w-0 overflow-hidden rounded-lg border bg-background text-[13px]"
          >
            <h3 className="border-b px-3 py-2 font-medium">
              {total === 1 ? "Proposed edit" : total + " proposed edits"}
            </h3>
            <ul className="max-h-72 divide-y overflow-y-auto overscroll-contain">
              {edits.map((edit, index) => {
                const { label, operation, before, after } = edit;
                const show = reveal(edit);
                const fill = operation.kind === "fill";
                return (
                  <li className="flex items-start gap-2 px-3 py-2" key={index}>
                    {total > 1 && (
                      <Checkbox
                        aria-label={`Include edit ${index + 1}: ${label} ${operation.kind}`}
                        className="mt-0.5"
                        checked={selected.includes(index)}
                        disabled={blocked}
                        onCheckedChange={(checked) => review.setSelected(index, checked)}
                      />
                    )}
                    <div className="min-w-0 flex-1">
                      <div className="text-xs font-medium text-muted-foreground">
                        {show ? (
                          <button
                            type="button"
                            onClick={show}
                            title={"Go to " + label}
                            className="text-left hover:underline"
                          >
                            <Glass kind="button" />
                            {"cell" in operation
                              ? operation.sheet ?? proposal.sheet
                              : proposal.sheet} · {label}
                          </button>
                        ) : (
                          label
                        )}
                      </div>
                      {before !== undefined && (
                        <del className="mt-1 block whitespace-pre-wrap wrap-anywhere border-s-2 border-destructive/40 ps-2 text-muted-foreground [&_span]:line-through [&_span]:decoration-destructive/60">
                          <Sample value={before} fill={fill} />
                        </del>
                      )}
                      <ins className="mt-1 block whitespace-pre-wrap wrap-anywhere border-s-2 border-success/55 ps-2 text-foreground no-underline">
                        <Sample value={after} fill={fill} />
                      </ins>
                    </div>
                  </li>
                );
              })}
            </ul>
            {(review.error || stale || otherSheet) && (
              <p role="alert" className="border-t px-3 py-2 text-xs text-destructive-foreground">
                {review.error ||
                  (stale
                    ? "Workbook changed. Request a fresh proposal."
                    : `Open ${proposal.sheet} to apply these changes.`)}
              </p>
            )}
            <div className="flex flex-wrap items-center justify-end gap-1.5 border-t px-2.5 py-2">
              {!all && selected.length > 0 && (
                <p className="w-full text-xs text-muted-foreground">Unchecked edits will be rejected.</p>
              )}
              <Button size="xs" variant="ghost" disabled={chat.running || applying} onClick={review.reject}>
                {total === 1 ? "Reject" : "Reject all"}
              </Button>
              <Button size="xs" disabled={!review.canAccept} onClick={review.accept}>
                {applying
                  ? "Applying…"
                  : total === 1
                  ? "Accept"
                  : all
                  ? "Accept all"
                  : `Accept selected (${selected.length})`}
              </Button>
            </div>
          </section>
        );
      }}
    />
  );
}
