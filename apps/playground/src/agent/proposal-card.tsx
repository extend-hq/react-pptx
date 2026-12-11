import * as React from 'react';
import type { PptxProposal } from '@extend-ai/react-pptx/agent';
import { Button } from '@/components/ui/button';

export function ProposalCard({
  proposal,
  readOnly,
}: {
  proposal: PptxProposal;
  readOnly: boolean;
}) {
  const [error, setError] = React.useState('');
  const [busy, setBusy] = React.useState(false);
  const edits = proposal.getEdits();
  return (
    <section
      aria-label="Proposed edits"
      className="min-w-0 overflow-hidden rounded-lg border bg-background text-[13px]"
    >
      <h3 className="border-b px-3 py-2 font-medium">
        {edits.length === 1 ? 'Proposed edit' : edits.length + ' proposed edits'}
      </h3>
      <ul className="max-h-72 divide-y overflow-y-auto overscroll-contain">
        {edits.map((edit, i) => (
          <li key={i} className="break-words px-3 py-2">
            <p className="text-xs font-medium text-muted-foreground">{edit.label}</p>
            {edit.before && (
              <del className="mt-1 block whitespace-pre-wrap border-s-2 border-destructive/40 ps-2">
                {edit.before}
              </del>
            )}
            {edit.after && (
              <ins className="mt-1 block whitespace-pre-wrap border-s-2 border-success/55 ps-2 no-underline">
                {edit.after}
              </ins>
            )}
          </li>
        ))}
      </ul>
      {error && (
        <p role="alert" className="px-3 py-2 text-xs text-destructive-foreground">
          {error}
        </p>
      )}
      <div className="flex justify-end gap-1.5 border-t p-2">
        <Button size="xs" variant="ghost" disabled={busy} onClick={() => proposal.discard()}>
          Reject
        </Button>
        <Button
          size="xs"
          disabled={readOnly || busy}
          onClick={async () => {
            setBusy(true);
            try {
              await proposal.accept();
            } catch (cause) {
              setError(cause instanceof Error ? cause.message : 'Could not apply the edits.');
            } finally {
              setBusy(false);
            }
          }}
        >
          Accept
        </Button>
      </div>
    </section>
  );
}
