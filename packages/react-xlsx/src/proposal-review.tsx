import * as React from "react";
import type { XlsxProposal, XlsxProposalSnapshot } from "./agent/proposal";

export interface XlsxProposalReviewRenderProps extends XlsxProposalSnapshot {
  setSelected(index: number, selected: boolean): void;
  applying: boolean;
  canAccept: boolean;
  accept(): void;
  reject(): void;
  error?: string;
}

export interface XlsxProposalReviewProps {
  proposal: XlsxProposal;
  readOnly?: boolean;
  renderReview?(review: XlsxProposalReviewRenderProps): React.ReactNode;
}

export function XlsxProposalReview({ proposal, readOnly, renderReview }: XlsxProposalReviewProps) {
  const snapshot = React.useSyncExternalStore(proposal.subscribe, proposal.getSnapshot, proposal.getSnapshot);
  const [failure, setFailure] = React.useState<{ snapshot: XlsxProposalSnapshot; message: string }>();
  const [applying, setApplying] = React.useState(false);
  const canAccept = !applying && !readOnly && snapshot.status === "open" && snapshot.selected.length > 0;
  const review: XlsxProposalReviewRenderProps = {
    ...snapshot,
    applying,
    setSelected: proposal.setSelected,
    canAccept,
    async accept() {
      if (!canAccept || proposal.getSnapshot() !== snapshot) return;
      try {
        setApplying(true);
        await proposal.accept();
      } catch (error) {
        setFailure({ snapshot, message: error instanceof Error ? error.message : String(error) });
      } finally {
        setApplying(false);
      }
    },
    reject: proposal.discard,
    error: failure?.snapshot === snapshot ? failure.message : undefined,
  };
  if (renderReview) return <>{renderReview(review)}</>;
  if (snapshot.status !== "open")
    return (
      <span role="status">{snapshot.status === "accepted" ? "Changes applied" : "Changes discarded"}</span>
    );
  return (
    <section aria-label="Proposed edits">
      <ul>
        {snapshot.edits.map((edit, i) => (
          <li key={i}>
            <label>
              <input
                type="checkbox"
                disabled={applying}
                checked={snapshot.selected.includes(i)}
                onChange={(event) => review.setSelected(i, event.target.checked)}
              />
              {proposal.sheet}!{edit.label} · {edit.operation.kind}{" "}
              {edit.before !== undefined && <del>{edit.before || "Blank"}</del>}{" "}
              <ins>{edit.after || "Clear"}</ins>
            </label>
          </li>
        ))}
      </ul>
      {review.error && <p role="alert">{review.error}</p>}
      <button type="button" disabled={!canAccept} onClick={review.accept}>
        Keep
      </button>
      <button type="button" disabled={applying} onClick={review.reject}>
        Discard
      </button>
    </section>
  );
}
