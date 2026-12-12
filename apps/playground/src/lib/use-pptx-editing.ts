import * as React from 'react';
import { parsePresentation } from '@extend-ai/react-pptx';
import {
  createPptxSession,
  type ObjectEdit,
  type PptxAgentSession,
  type PptxSessionOptions,
} from '@extend-ai/react-pptx/agent';
import { disposeAgentChat } from '@/agent/use-agent-chat';

export function usePptxEditing(opened: { source: string | File }, options: PptxSessionOptions) {
  const [loaded, setLoaded] = React.useState<{
    opened: typeof opened;
    session: PptxAgentSession;
  }>();
  const [busy, setBusy] = React.useState(false);
  const [error, setError] = React.useState<string | null>(null);
  const session = loaded?.opened === opened ? loaded.session : undefined;
  const active = React.useRef<PptxAgentSession | undefined>(undefined);
  const latest = React.useRef(options);
  latest.current = options;
  const [, refresh] = React.useReducer((n) => n + 1, 0);

  React.useEffect(() => {
    const abort = new AbortController();
    let current: PptxAgentSession | undefined;
    setError(null);
    setBusy(false);
    setLoaded(undefined);
    void (async () => {
      try {
        let buffer: ArrayBuffer;
        if (typeof opened.source === 'string') {
          const response = await fetch(opened.source, { signal: abort.signal });
          if (!response.ok) throw new Error('The presentation could not be loaded.');
          buffer = await response.arrayBuffer();
        } else buffer = await opened.source.arrayBuffer();
        const bytes = new Uint8Array(buffer);
        const parsed = await parsePresentation(bytes, { signal: abort.signal });
        if (abort.signal.aborted) return;
        current = createPptxSession(bytes, parsed, {
          isReadOnly: () => !!latest.current.isReadOnly?.(),
          view: {
            getContext: () => latest.current.view?.getContext(),
            getSelection: () => latest.current.view?.getSelection?.(),
            reveal: (id) => latest.current.view?.reveal(id) ?? false,
            revealTarget: (target) =>
              latest.current.view?.revealTarget?.(target) ??
              latest.current.view?.reveal(target.block) ??
              false,
            select: (target) => latest.current.view?.select?.(target) ?? false,
          },
        });
        current.subscribe(refresh);
        active.current = current;
        setLoaded({ opened, session: current });
      } catch (cause) {
        if (!abort.signal.aborted)
          setError(
            cause instanceof Error ? cause.message : 'The presentation could not be loaded.',
          );
      }
    })();
    return () => {
      abort.abort();
      if (current) {
        disposeAgentChat(current);
        current.close();
      }
      active.current = undefined;
    };
  }, [opened]);

  const update = React.useCallback(
    async (edit: ObjectEdit | 'undo' | 'redo') => {
      if (!session) return;
      setBusy(true);
      setError(null);
      try {
        if (edit === 'undo') await session.undo();
        else if (edit === 'redo') await session.redo();
        else await session.editObject(edit);
      } catch (cause) {
        if (session === active.current)
          setError(cause instanceof Error ? cause.message : 'The change could not be saved.');
      } finally {
        if (session === active.current) setBusy(false);
      }
    },
    [session],
  );

  return {
    session,
    ready: !!session,
    busy,
    error,
    revision: session?.getRevision() ?? 0,
    canUndo: session?.canUndo() ?? false,
    canRedo: session?.canRedo() ?? false,
    update,
    download: async (name: string) => {
      if (!session) return;
      const bytes = await session.exportBytes();
      const href = URL.createObjectURL(new Blob([new Uint8Array(bytes)]));
      const link = document.createElement('a');
      link.href = href;
      link.download = name;
      link.click();
      setTimeout(() => URL.revokeObjectURL(href), 1000);
    },
  };
}
