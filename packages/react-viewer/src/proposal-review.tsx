import * as React from 'react';
import type { PptxProposal, PptxProposalSnapshot } from './agent/proposal';

export interface PptxProposalReviewRenderProps extends PptxProposalSnapshot {
  setSelected(index: number, selected: boolean): void;
  canAccept: boolean;
  accept(): void;
  reject(): void;
  error?: string | undefined;
}

export interface PptxProposalReviewProps {
  proposal: Pick<PptxProposal, 'subscribe' | 'getSnapshot' | 'setSelected' | 'accept' | 'discard'>;
  readOnly?: boolean;
  renderReview?(review: PptxProposalReviewRenderProps): React.ReactNode;
}

export function PptxProposalReview(props: PptxProposalReviewProps): React.ReactElement {
  const { proposal, readOnly, renderReview } = props;
  const snapshot = React.useSyncExternalStore(
    proposal.subscribe,
    proposal.getSnapshot,
    proposal.getSnapshot,
  );
  const [failure, setFailure] = React.useState<{
    snapshot: PptxProposalSnapshot;
    message: string;
  }>();
  const { selected } = snapshot;
  const canAccept = !readOnly && snapshot.status === 'open' && selected.length > 0;
  const review: PptxProposalReviewRenderProps = {
    ...snapshot,
    canAccept,
    error: failure?.snapshot === snapshot ? failure.message : undefined,
    setSelected: (index, checked) => proposal.setSelected(index, checked),
    accept() {
      if (!canAccept || proposal.getSnapshot() !== snapshot) return;
      void proposal.accept({ only: selected }).catch((error) => {
        setFailure({
          snapshot: proposal.getSnapshot(),
          message: error instanceof Error ? error.message : 'Could not apply the edits.',
        });
      });
    },
    reject() {
      proposal.discard();
    },
  };
  if (renderReview) return <>{renderReview(review)}</>;
  if (snapshot.status === 'accepting') return <span role="status">Applying edits…</span>;
  if (snapshot.status !== 'open')
    return (
      <span role="status">
        {snapshot.status === 'accepted'
          ? `Accepted ${snapshot.acceptedIndices.length} of ${snapshot.edits.length} edits`
          : 'Edits rejected'}
      </span>
    );
  return (
    <section aria-label="Proposed edits">
      <ul>
        {snapshot.edits.map((edit, index) => (
          <li key={index}>
            <label>
              <input
                type="checkbox"
                checked={selected.includes(index)}
                onChange={(e) => review.setSelected(index, e.target.checked)}
              />{' '}
              {edit.label}
            </label>
            {edit.before !== undefined && (
              <div>
                <del>{edit.before}</del>
              </div>
            )}
            {edit.after !== undefined && (
              <div>
                <ins>{edit.after}</ins>
              </div>
            )}
          </li>
        ))}
      </ul>
      {review.error && <p role="alert">{review.error}</p>}
      <button type="button" onClick={review.reject}>
        Reject all
      </button>
      <button type="button" disabled={!canAccept} onClick={review.accept}>
        {selected.length === snapshot.edits.length
          ? 'Accept all'
          : 'Accept selected and reject the rest'}
      </button>
    </section>
  );
}
