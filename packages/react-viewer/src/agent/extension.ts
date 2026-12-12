import type { PresentationDocument } from '@extend-ai/react-pptx-model';
import type { PptxProposal } from './proposal';
import {
  createTurnTools,
  type createPptxTools,
  type PptxToolsOptions,
  type PptxToolSession,
} from './tools';
import {
  callAgentTool,
  listAgentTools,
  errorResult,
  type AgentTool,
  type AgentToolResult,
} from './tool';
import { revealWords, countWords } from './stream-words';
import { changedSpan, previewChanges, previewModel } from './preview';
import type { PptxChange } from './ops';
export { streamingTextPrefix } from './stream-words';

export type PptxToolStreamEvent =
  | { type: 'tool-start'; id: string; name: string }
  | { type: 'tool-input-delta'; id: string; delta: string }
  | { type: 'tool-input'; id: string; input: unknown }
  | { type: 'tool-result'; id: string; result: AgentToolResult }
  | { type: 'tool-abandoned'; id: string };

export interface LiveEditWriting {
  toolCallId: string;
  blocks: string[];
  changes: readonly PptxChange[];
}

export interface PptxAgentStream {
  handle(event: PptxToolStreamEvent): void;
  flush(): void;
  settle(): void;
  getWriting(): readonly LiveEditWriting[];
  getPreview(): PresentationDocument | undefined;
  subscribe(listener: () => void): () => void;
}

export interface PptxStreamText {
  block: string;
  start: number;
  text: string;
}
export interface PptxAgentOptions extends PptxToolsOptions {
  onStreamText?: (addition: PptxStreamText) => void;
  streaming?: boolean;
  animateWords?: boolean;
  readOnly?: boolean;
}
export type PptxTools = ReturnType<typeof createPptxTools>;
export interface PptxAgent extends PptxTools {
  listTools(): ReturnType<typeof listAgentTools>;
  callTool(name: string, input: unknown, toolCallId?: string): Promise<AgentToolResult>;
  stream?: PptxAgentStream;
}

function createStream(
  session: PptxToolSession,
  { signal, onStreamText, animateWords = true, operations }: PptxAgentOptions,
  observed: () => number,
  calls: Map<string, Promise<AgentToolResult>>,
  close: () => void,
): PptxAgentStream & { finishInput(id: string): Promise<void> } {
  const inputs = new Map<string, string>();
  const allowed = operations ? new Set(operations) : undefined;
  const listeners = new Set<() => void>();
  let writing: LiveEditWriting[] = [];
  let preview: PresentationDocument | undefined;
  let timer: ReturnType<typeof setTimeout> | undefined;
  let settled = false;
  const waiting = new Map<string, () => void>();
  const pending = new Set<string>();
  const flush = () => paint(false);
  function paint(animate = animateWords) {
    pending.clear();
    clearTimeout(timer);
    timer = undefined;
    const model = session.getModel();
    const next: LiveEditWriting[] = [];
    if (!session.isReadOnly())
      for (const [toolCallId, raw] of inputs) {
        const changes = previewChanges(model, session.getRevision(), raw, observed(), allowed);
        if (!changes.length) continue;
        if (animate) {
          const prior = writing.find((w) => w.toolCallId === toolCallId);
          const frame = { words: 1, pending: false };
          for (const [i, c] of changes.entries()) {
            const old = prior?.changes[i];
            const from = old?.block === c.block ? old.after : c.before;
            const { start, to } = changedSpan(from, c.after);
            const addition = c.after.slice(start, to);
            if (!addition) continue;
            const wordCount = countWords(addition);
            if (wordCount > 12) frame.words = Math.max(frame.words, Math.ceil(wordCount / 6));
            const shown = revealWords(addition, 0, frame);
            if (shown.length < addition.length) {
              c.after = c.after.slice(0, start) + shown + c.after.slice(to);
              pending.add(toolCallId);
            }
          }
        }
        next.push({ toolCallId, blocks: changes.map((c) => c.block), changes });
      }
    if (pending.size) timer = setTimeout(paint, 36);
    for (const [id, resolve] of waiting) if (!pending.has(id)) resolve();
    if (!next.length && !writing.length) return;
    const previous = writing;
    writing = next;
    preview = next.length
      ? previewModel(
          model,
          next.flatMap((entry) => entry.changes),
        )
      : undefined;
    for (const listener of listeners) listener();
    if (onStreamText)
      for (const entry of next) {
        const earlier = previous.find((item) => item.toolCallId === entry.toolCallId);
        entry.changes.forEach((change, i) => {
          const prior = earlier?.changes[i];
          const from = prior?.block === change.block ? prior.after : change.before;
          const { start, to } = changedSpan(from, change.after);
          if (to > start)
            onStreamText({ block: change.block, start, text: change.after.slice(start, to) });
        });
      }
  }
  const unsubscribe = session.subscribe?.(() => {
    inputs.clear();
    flush();
  });
  function settle() {
    if (settled) return;
    settled = true;
    close();
    signal?.removeEventListener('abort', settle);
    unsubscribe?.();
    inputs.clear();
    flush();
    listeners.clear();
  }
  if (signal?.aborted) settle();
  else signal?.addEventListener('abort', settle, { once: true });
  return {
    async finishInput(id) {
      if (!pending.has(id)) return;
      await new Promise<void>((resolve) => {
        const done = () => {
          clearTimeout(timeout);
          waiting.delete(id);
          resolve();
        };
        const timeout = setTimeout(() => {
          flush();
          done();
        }, 480);
        waiting.set(id, done);
      });
    },
    handle(event) {
      if (settled) return;
      const { id } = event;
      if (event.type === 'tool-result' || event.type === 'tool-abandoned') {
        if (!calls.has(id)) {
          const result =
            event.type === 'tool-result'
              ? event.result
              : errorResult('The tool call was abandoned.');
          calls.set(id, Promise.resolve(result));
        }
        if (inputs.delete(id)) flush();
        return;
      }
      if (calls.has(id)) return;
      if (event.type === 'tool-start') {
        if (event.name === 'pptx_edit') inputs.set(id, '');
        return;
      }
      if (!inputs.has(id)) return;
      if (event.type === 'tool-input-delta') {
        inputs.set(id, inputs.get(id) + event.delta);
        timer ??= setTimeout(paint, 36);
        return;
      }
      try {
        inputs.set(id, JSON.stringify(event.input) ?? '');
      } catch {
        inputs.delete(id);
      }
      paint();
    },
    flush,
    settle,
    getWriting: () => writing,
    getPreview: () => preview,
    subscribe(listener) {
      listeners.add(listener);
      return () => {
        listeners.delete(listener);
      };
    },
  };
}

// Only the pending review survives a turn. Tool calls and cancellation belong to one run.
const reviews = new WeakMap<PptxToolSession, Map<string, PptxProposal>>();

function rememberReview(session: PptxToolSession, key: string, proposal: PptxProposal) {
  let open = reviews.get(session);
  if (!open) {
    open = new Map();
    reviews.set(session, open);
  }
  if (open.get(key) === proposal) return;
  open.set(key, proposal);
  const unsubscribe = proposal.subscribe(() => {
    if (proposal.status !== 'accepted' && proposal.status !== 'discarded') return;
    unsubscribe();
    if (open.get(key) === proposal) open.delete(key);
  });
}

let nextTurn = 0;
/** Compatible proposal turns on the same session continue the open review. */
export function createPptxAgent(
  session: PptxToolSession,
  options: PptxAgentOptions = {},
): PptxAgent {
  const turnId =
    options.turnId ?? globalThis.crypto?.randomUUID?.() ?? `turn-${Date.now()}-${++nextTurn}`;
  const edits = options.readOnly ? 'off' : (options.edits ?? 'apply');
  const key =
    edits === 'propose' && !options.editTools?.length && !session.isReadOnly()
      ? JSON.stringify([
          options.commentAuthor ?? 'Assistant',
          options.operations && [...new Set(options.operations)].sort(),
          options.onRefusal,
        ])
      : undefined;
  const kit = createTurnTools(
    session,
    {
      ...options,
      turnId,
      edits,
      onProposal(proposal) {
        if (key !== undefined) rememberReview(session, key, proposal);
        options.onProposal?.(proposal);
      },
    },
    key === undefined ? undefined : reviews.get(session)?.get(key),
  );
  const calls = new Map<string, Promise<AgentToolResult>>();
  let settled = false;
  const stream =
    options.streaming && edits === 'apply' && kit.tools.some((t) => t.name === 'pptx_edit')
      ? createStream(session, options, kit.getObservedRevision, calls, () => {
          settled = true;
          calls.clear();
        })
      : undefined;
  const tools: AgentTool[] = kit.tools.map((tool) => ({
    ...tool,
    execute(input, context) {
      const id = context?.toolCallId;
      const previous = id === undefined ? undefined : calls.get(id);
      if (previous) return previous;
      const result = Promise.resolve().then(async () => {
        if (id !== undefined && stream) await stream.finishInput(id);
        if (settled || options.signal?.aborted) return errorResult('The turn was stopped.');
        const result = await tool.execute(input, {
          ...context,
          turnId: options.turnId ?? context?.turnId ?? turnId,
        });
        if (id !== undefined) stream?.handle({ type: 'tool-result', id, result });
        return result;
      });
      if (id !== undefined) calls.set(id, result);
      return result;
    },
  }));
  return {
    ...kit,
    tools,
    listTools: () => listAgentTools(tools),
    callTool: (name, input, id) =>
      callAgentTool(tools, name, input, id === undefined ? {} : { toolCallId: id }),
    ...(stream ? { stream } : {}),
  };
}
