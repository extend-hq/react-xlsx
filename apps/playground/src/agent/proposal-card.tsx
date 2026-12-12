import { ArrowRight, Redo2, Undo2 } from "lucide-react";
import { XlsxProposalReview } from "@extend-ai/react-xlsx";
import type { XlsxProposal } from "@extend-ai/react-xlsx/agent";
import { Checkbox } from "@/components/ui/checkbox";
import { Button } from "@/components/ui/button";
import type { WorkbookChat } from "./use-workbook-chat";

function Sample({ value, fill }: { value: string; fill: boolean }) {
  return (
    <span title={value} className="inline-flex min-w-0 items-center gap-1">
      {fill && value && (
        <span className="size-3 shrink-0 rounded-sm border" style={{ backgroundColor: "#" + value }} />
      )}
      <span className="truncate">{value || (fill ? "No fill" : "Blank")}</span>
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
}: {
  chat: WorkbookChat;
  proposal: XlsxProposal;
  id: string;
  revision?: number;
  readOnly: boolean;
  undone?: boolean;
}) {
  const stale = revision !== chat.revision;
  const otherSheet = chat.sheet !== proposal.sheet;
  return (
    <XlsxProposalReview
      proposal={proposal}
      readOnly={readOnly || chat.running || stale || otherSheet}
      renderReview={(review) => {
        const open = review.status === "open";
        const count = open ? review.selected.length : review.acceptedIndices.length;
        if (review.status === "discarded")
          return (
            <p role="status" className="text-xs text-muted-foreground">
              Changes discarded
            </p>
          );
        return (
          <section
            data-slot={open ? undefined : "changes-card"}
            aria-label="Workbook edits"
            className="min-w-0 overflow-hidden rounded-lg border bg-background text-[13px]"
          >
            <h3 className="flex items-center justify-between gap-2 border-b px-3 py-2 font-medium">
              <span className="truncate">
                {open ? (stale ? "Outdated · " : "Proposed · ") : ""}
                {proposal.sheet}
              </span>
              <span className="shrink-0 text-muted-foreground" role="status">
                {count} of {review.edits.length} {open ? "selected" : undone ? "undone" : "applied"}
              </span>
            </h3>
            {open && (
              <p role="status" className="px-3 py-1.5 text-muted-foreground">
                No changes applied yet.
              </p>
            )}
            <ul className="max-h-72 divide-y overflow-y-auto overscroll-contain">
              {review.edits.map(({ label, before, after, operation }, index) => {
                if (!open && !review.acceptedIndices.includes(index)) return null;
                const fill = operation.kind === "fill";
                return (
                  <li className="flex items-center gap-2 px-3 py-2" key={index}>
                    {open && (
                      <Checkbox
                        aria-label={`Include ${label} ${operation.kind}`}
                        disabled={chat.running || review.applying}
                        checked={review.selected.includes(index)}
                        onCheckedChange={(checked) => review.setSelected(index, checked)}
                      />
                    )}
                    {!("cell" in operation) ? (
                      <div className="min-w-0 flex-1 break-words">
                        <div className="font-medium">{label}</div>
                        <div className="mt-1 text-muted-foreground">{after}</div>
                      </div>
                    ) : (
                      <>
                        <button
                          disabled={operation.sheet !== undefined && operation.sheet !== chat.sheet}
                          type="button"
                          title={`Go to ${label}`}
                          onClick={() => chat.reveal(operation.sheet ?? proposal.sheet, operation.cell)}
                          className="min-w-8 text-left font-medium text-brand hover:underline"
                        >
                          {label}
                        </button>
                        <div className="flex min-w-0 flex-1 items-center gap-1.5 font-mono text-[11px]">
                          {before !== undefined && (
                            <>
                              <span className="flex min-w-0 max-w-[40%] text-muted-foreground">
                                <Sample value={before} fill={fill} />
                              </span>
                              <ArrowRight className="size-3 shrink-0 text-muted-foreground" />
                            </>
                          )}
                          <Sample value={after} fill={fill} />
                        </div>
                      </>
                    )}
                  </li>
                );
              })}
            </ul>
            {open && !chat.running && (
              <>
                {(review.error || stale || otherSheet) && (
                  <p role="alert" className="px-3 pt-2 text-destructive">
                    {review.error ||
                      (stale
                        ? "Workbook changed. Request a fresh proposal."
                        : `Open ${proposal.sheet} to apply these changes.`)}
                  </p>
                )}
                <div className="flex flex-wrap items-center justify-end gap-1.5 border-t px-2.5 py-2">
                  <Button size="xs" variant="ghost" disabled={review.applying} onClick={review.reject}>
                    Discard
                  </Button>
                  <Button
                    size="xs"
                    className="border-brand bg-brand text-brand-foreground shadow-brand/24 hover:bg-brand/90 data-pressed:bg-brand/90"
                    disabled={!review.canAccept}
                    onClick={review.accept}
                  >
                    {review.applying ? "Applying…" : "Keep"}
                  </Button>
                </div>
              </>
            )}
            {!open && chat.redoTurnId === id && (
              <div className="flex justify-end border-t px-2.5 py-2">
                <Button size="xs" variant="ghost" disabled={chat.running} onClick={() => chat.redoTurn(id)}>
                  <Redo2 />
                  Redo changes
                </Button>
              </div>
            )}
            {!open && chat.undoTurnId === id && (
              <div className="flex justify-end border-t px-2.5 py-2">
                <Button size="xs" variant="ghost" disabled={chat.running} onClick={() => chat.undoTurn(id)}>
                  <Undo2 />
                  Undo changes
                </Button>
              </div>
            )}
          </section>
        );
      }}
    />
  );
}
