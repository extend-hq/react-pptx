import {
  createPptxAgent,
  type PptxAgentSession,
  type PptxAgentStream,
  type PptxProposal,
  type AgentToolResult,
} from '@extend-ai/react-pptx/agent';
import {
  AgentHarnessError,
  type AgentConversation,
  type AgentErrorKind,
  type AgentHarnessId,
  type AgentHarnessModule,
  type AgentModelConfig,
  type AgentStopReason,
  type AgentTurnEvent,
} from './types';

/**
 * The conversation the assistant panel shows, and the one place that runs a
 * turn: it gives the model the document tools, turns what comes back into
 * messages, and keeps what is needed to take a turn's edits out again.
 *
 * It knows nothing about React or about any one SDK.
 */

export type ChatToolState =
  /** The model is still writing the call's input. */
  | 'input'
  | 'running'
  | 'done'
  /** The tool ran and reported an error, which the model was shown. */
  | 'failed'
  /** The call never ran: the turn was stopped or the reply was cut off. */
  | 'abandoned';

export interface ChatTextPart {
  type: 'text';
  text: string;
}

export interface ChatReasoningPart {
  type: 'reasoning';
  text: string;
  /** False while the model is still thinking this thought. */
  done: boolean;
}

export interface ChatToolPart {
  type: 'tool';
  id: string;
  name: string;
  /** The call's input as JSON text, as far as it has arrived. */
  inputText: string;
  input?: unknown;
  result?: AgentToolResult;
  state: ChatToolState;
}

export type ChatPart = ChatTextPart | ChatReasoningPart | ChatToolPart;

export interface ChatChange {
  block: string;
  change: 'changed' | 'created' | 'removed';
  /**
   * The start of the block's text, to name it by: as it reads now, or as it
   * read before the turn for a block the turn removed.
   */
  preview: string;
}

export interface ChatUserMessage {
  id: string;
  role: 'user';
  text: string;
  /** The note on the user's selection and screen that went with the message. */
  context?: string;
}

export interface ChatAssistantMessage {
  id: string;
  role: 'assistant';
  turnId: string;
  harness: AgentHarnessId;
  model: string;
  parts: ChatPart[];
  status: 'working' | 'done' | 'stopped' | 'failed';
  stopReason?: AgentStopReason;
  error?: { kind: AgentErrorKind; message: string };
  usage?: { inputTokens: number; outputTokens: number };
  /** What the turn came to in the document, block by block. */
  changes: ChatChange[];
  proposal?: PptxProposal;
  proposalDecision?: string;
  /** The user took this turn's changes out again. */
  reverted: boolean;
  canUndo?: boolean;
}

/** A conversation status message. */
export interface ChatNote {
  id: string;
  role: 'note';
  text: string;
}

export type ChatMessage = ChatUserMessage | ChatAssistantMessage | ChatNote;

export interface AgentChatState {
  messages: readonly ChatMessage[];
  running: boolean;
  writing: ReturnType<PptxAgentStream['getWriting']>;
  preview: ReturnType<PptxAgentStream['getPreview']>;
}

export interface AgentChatOptions {
  store: PptxAgentSession;
  loadHarness(id: AgentHarnessId): Promise<AgentHarnessModule>;
  /** What to call each harness and model in notes. */
  describe?(config: AgentModelConfig): string;
}

export interface AgentTurnOptions {
  /** The assistant may read the document but not change it. */
  readOnly: boolean;
  proposeEdits?: boolean;
  streamEdits?: boolean;
}

export interface AgentChat {
  getState(): AgentChatState;
  subscribe(listener: () => void): () => void;
  /** Runs one turn. Resolves when it is over, however it ended. */
  send(prompt: string, config: AgentModelConfig, options: AgentTurnOptions): Promise<void>;
  stop(): void;
  /** Forgets the conversation. The document stays as it is. */
  reset(): void;
  /** Reverts a turn while preserving independent changes made later. */
  revert(messageId: string): Promise<void>;
  /** Scrolls a block into view. */
  reveal(block: string): boolean;
  /**
   * The text the user has selected in the document, which a message sent now
   * would point the model at. Nothing when there is only a caret.
   */
  getSelection(): string | undefined;
  /** Stops a running turn and stops listening to the document. */
  dispose(): void;
}

const isEditTool = (name: string) => name === 'pptx_edit';
// How often the panel is told about text that is streaming in.
const NOTIFY_INTERVAL_MS = 40;

let nextId = 0;
function newId(prefix: string): string {
  nextId += 1;
  const random =
    typeof crypto !== 'undefined' && 'randomUUID' in crypto
      ? crypto.randomUUID()
      : `${Date.now().toString(36)}-${nextId}`;
  return `${prefix}-${random}`;
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

type TouchedBlock = ChatChange;

/** The blocks a tool result says the call changed, if it says. */
function changesIn(result: AgentToolResult): TouchedBlock[] {
  const touched = result.structuredContent?.touched;
  if (!Array.isArray(touched)) {
    return [];
  }
  return touched.filter(
    (entry): entry is TouchedBlock =>
      isRecord(entry) &&
      typeof entry.block === 'string' &&
      typeof entry.preview === 'string' &&
      (entry.change === 'changed' || entry.change === 'created' || entry.change === 'removed'),
  );
}

/**
 * The blocks a finished edit call left changed or added, in the order the
 * tool reported them. Undefined for anything else: a part that is not an edit
 * call, or a call that has not finished or did not go through.
 */
export function editedBlocks(part: ChatPart): string[] | undefined {
  if (
    part.type !== 'tool' ||
    !isEditTool(part.name) ||
    part.state !== 'done' ||
    !part.result ||
    part.result.structuredContent?.proposed === true
  ) {
    return undefined;
  }
  return changesIn(part.result)
    .filter((entry) => entry.change !== 'removed')
    .map((entry) => entry.block);
}

function describeFailure(error: unknown): {
  kind: AgentErrorKind;
  message: string;
} {
  if (error instanceof AgentHarnessError) {
    return { kind: error.kind, message: error.message };
  }
  return {
    kind: 'other',
    message: error instanceof Error ? error.message : String(error),
  };
}

export function createAgentChat(options: AgentChatOptions): AgentChat {
  const { store } = options;
  let messages: ChatMessage[] = [];
  let state: AgentChatState = { messages, running: false, writing: [], preview: undefined };
  const listeners = new Set<() => void>();
  let conversation: { key: string; value: AgentConversation } | undefined;
  let running: { controller: AbortController; stream: PptxAgentStream | undefined } | undefined;
  /** Counts resets, so a turn that outlives one knows not to report. */
  let generation = 0;
  let notifyTimer: ReturnType<typeof setTimeout> | undefined;

  const publish = (): void => {
    if (notifyTimer !== undefined) {
      clearTimeout(notifyTimer);
      notifyTimer = undefined;
    }
    state = {
      messages: messages.map((m) =>
        m.role === 'assistant'
          ? { ...m, canUndo: store.canRevert(m.turnId), reverted: store.wasReverted(m.turnId) }
          : m,
      ),
      running: running !== undefined,
      writing: running?.stream?.getWriting() ?? [],
      preview: running?.stream?.getPreview(),
    };
    for (const listener of [...listeners]) {
      listener();
    }
  };

  /** Tells the panel soon, so that a stream of small pieces is one update. */
  const publishSoon = (): void => {
    notifyTimer ??= setTimeout(() => {
      notifyTimer = undefined;
      publish();
    }, NOTIFY_INTERVAL_MS);
  };

  const replace = (
    id: string,
    update: (message: ChatAssistantMessage) => ChatAssistantMessage,
  ): void => {
    messages = messages.map((message) =>
      message.id === id && message.role === 'assistant' ? update(message) : message,
    );
  };

  const pending = new Map<PptxProposal, { messageId: string; unsubscribe(): void }>();
  let decisions: string[] = [];
  const clearProposals = () => {
    for (const [proposal, { unsubscribe }] of pending) {
      unsubscribe();
      proposal.discard();
    }
    pending.clear();
    decisions = [];
  };

  const watchProposal = (proposal: PptxProposal, messageId: string) => {
    const previous = pending.get(proposal);
    if (previous) {
      previous.unsubscribe();
      replace(previous.messageId, (message) => ({ ...message, proposal: undefined }));
    }
    const unsubscribe = proposal.subscribe(() => {
      const status = proposal.getStatus();
      if (status !== 'accepted' && status !== 'discarded') return;
      unsubscribe();
      pending.delete(proposal);
      const total = proposal.getEdits().length;
      const count = proposal.getSnapshot().acceptedIndices.length;
      const label =
        status === 'accepted' && count !== total
          ? `Accepted ${count} of ${total} edits`
          : (status === 'accepted' ? 'Accepted ' : 'Rejected ') +
            total +
            (total === 1 ? ' edit' : ' edits');
      decisions.push(
        `${label}. Re-read the current document before relying on earlier proposed text.`,
      );
      replace(messageId, (current) => ({
        ...current,
        proposal: undefined,
        proposalDecision: label,
      }));
      publish();
    });
    pending.set(proposal, { messageId, unsubscribe });
  };

  const applyEvent = (
    message: ChatAssistantMessage,
    event: AgentTurnEvent,
  ): ChatAssistantMessage => {
    const parts = message.parts;
    const last = parts[parts.length - 1];
    const withPart = (index: number, part: ChatPart): ChatPart[] => {
      const next = [...parts];
      next[index] = part;
      return next;
    };
    const toolAt = (id: string): number =>
      parts.findIndex((part) => part.type === 'tool' && part.id === id);
    /** A thought is over once anything else follows it. */
    const closed = (): ChatPart[] =>
      last?.type === 'reasoning' && !last.done
        ? withPart(parts.length - 1, { ...last, done: true })
        : parts;

    switch (event.type) {
      case 'text': {
        if (!event.delta) {
          return message;
        }
        return last?.type === 'text'
          ? {
              ...message,
              parts: withPart(parts.length - 1, {
                ...last,
                text: last.text + event.delta,
              }),
            }
          : {
              ...message,
              parts: [...closed(), { type: 'text', text: event.delta }],
            };
      }
      case 'reasoning': {
        if (!event.delta) {
          return message;
        }
        return last?.type === 'reasoning' && !last.done
          ? {
              ...message,
              parts: withPart(parts.length - 1, {
                ...last,
                text: last.text + event.delta,
              }),
            }
          : {
              ...message,
              parts: [...parts, { type: 'reasoning', text: event.delta, done: false }],
            };
      }
      case 'tool-start':
        return {
          ...message,
          parts: [
            ...closed(),
            {
              type: 'tool',
              id: event.id,
              name: event.name,
              inputText: '',
              state: 'input',
            },
          ],
        };
      case 'tool-input-delta':
      case 'tool-input':
      case 'tool-abandoned':
      case 'tool-result': {
        const at = toolAt(event.id);
        const tool = parts[at];
        if (tool?.type !== 'tool') {
          return message;
        }
        if (event.type === 'tool-input-delta') {
          return {
            ...message,
            parts: withPart(at, {
              ...tool,
              inputText: tool.inputText + event.delta,
            }),
          };
        }
        if (event.type === 'tool-input') {
          return {
            ...message,
            parts: withPart(at, {
              ...tool,
              input: event.input,
              state: 'running',
            }),
          };
        }
        if (event.type === 'tool-abandoned') {
          return {
            ...message,
            parts: withPart(at, { ...tool, state: 'abandoned' }),
          };
        }
        return {
          ...message,
          parts: withPart(at, {
            ...tool,
            result: event.result,
            state: event.result.isError ? 'failed' : 'done',
          }),
          changes:
            isEditTool(tool.name) && event.result.structuredContent?.proposed !== true
              ? [
                  ...new Map(
                    [...message.changes, ...changesIn(event.result)].map((c) => [c.block, c]),
                  ).values(),
                ]
              : message.changes,
        };
      }
      case 'usage':
        return {
          ...message,
          usage: {
            inputTokens: event.inputTokens,
            outputTokens: event.outputTokens,
          },
        };
    }
  };

  const stopListening = store.subscribe(publish);
  /** Leaves no part of a turn that is over looking as if it were under way. */
  const settled = (message: ChatAssistantMessage): ChatPart[] =>
    message.parts.map((part) =>
      part.type === 'reasoning' && !part.done
        ? { ...part, done: true }
        : part.type === 'tool' && (part.state === 'input' || part.state === 'running')
          ? { ...part, state: 'abandoned' }
          : part,
    );

  return {
    getState: () => state,
    subscribe(listener) {
      listeners.add(listener);
      return () => {
        listeners.delete(listener);
      };
    },

    async send(prompt, config, turn) {
      const text = prompt.trim();
      if (!text || running) {
        return;
      }
      const turnId = newId('turn');
      const messageId = newId('assistant');
      const mine = generation;
      const controller = new AbortController();

      let updatedProposal: PptxProposal | undefined;
      const kit = createPptxAgent(store, {
        onProposal: (proposal) => {
          updatedProposal = proposal;
        },
        turnId,
        edits: turn.readOnly ? 'off' : turn.proposeEdits ? 'propose' : 'apply',
        signal: controller.signal,
        streaming: turn.streamEdits ?? true,
        animateWords: !globalThis.matchMedia?.('(prefers-reduced-motion: reduce)').matches,
      });
      const note = kit.getContext();
      const contextText = [...decisions, note].filter(Boolean).join('\n');
      decisions = [];
      const context = contextText
        ? `<document_context>\n${contextText}\n</document_context>`
        : undefined;
      running = { controller, stream: kit.stream };
      kit.stream?.subscribe(publish);

      // A conversation is kept in its harness's own format, and a provider
      // may refuse a history that another model, or another server, wrote.
      // So a change of any of these starts a new one, and the panel says so.
      const key = [
        config.harness,
        config.provider,
        config.model,
        config.baseURL ?? '',
        config.openaiApi ?? '',
      ].join('\n');
      const startsAfresh = conversation !== undefined && conversation.key !== key;
      messages = [
        ...messages,
        ...(startsAfresh
          ? [
              {
                id: newId('note'),
                role: 'note' as const,
                text: `Now using ${options.describe?.(config) ?? config.model}. It has not seen the messages above.`,
              },
            ]
          : []),
        {
          id: newId('user'),
          role: 'user',
          text,
          ...(note === undefined ? {} : { context: note }),
        },
        {
          id: messageId,
          role: 'assistant',
          turnId,
          harness: config.harness,
          model: config.model,
          parts: [],
          status: 'working',
          changes: [],
          reverted: false,
        },
      ];
      publish();

      const finish = (
        update: (message: ChatAssistantMessage) => Partial<ChatAssistantMessage>,
      ): void => {
        kit.stream?.settle();
        if (running?.controller === controller) {
          running = undefined;
        }
        const proposal = updatedProposal?.status === 'open' ? updatedProposal : undefined;
        if (mine !== generation) {
          proposal?.discard();
          return;
        }
        if (proposal) watchProposal(proposal, messageId);
        replace(messageId, (message) => ({
          ...message,
          ...(proposal ? { proposal } : {}),
          parts: settled(message),
          ...update(message),
        }));
        publish();
      };

      try {
        if (!conversation || conversation.key !== key) {
          const harness = await options.loadHarness(config.harness);
          if (controller.signal.aborted) {
            throw new DOMException('The turn was stopped.', 'AbortError');
          }
          conversation = { key, value: harness.createConversation() };
        }
        const result = await conversation.value.send({
          config,
          system: kit.instructions,
          prompt: text,
          ...(context === undefined ? {} : { context }),
          tools: kit.tools,
          turnId,
          signal: controller.signal,
          onEvent(event) {
            if (mine !== generation) {
              return;
            }
            if ('id' in event) kit.stream?.handle(event);
            replace(messageId, (message) => applyEvent(message, event));
            // The beginning and end of a tool call are worth showing at
            // once. Text and tool input arrive in a stream of small pieces.
            if (
              event.type === 'text' ||
              event.type === 'reasoning' ||
              event.type === 'tool-input-delta' ||
              event.type === 'usage'
            ) {
              publishSoon();
            } else {
              publish();
            }
          },
        });
        finish(() => ({ status: 'done', stopReason: result.stopReason }));
      } catch (error) {
        finish(() =>
          controller.signal.aborted
            ? { status: 'stopped' }
            : { status: 'failed', error: describeFailure(error) },
        );
      }
    },

    stop() {
      running?.controller.abort();
    },

    reset() {
      generation += 1;
      running?.controller.abort();
      running = undefined;
      conversation?.value.reset();
      conversation = undefined;
      clearProposals();
      messages = [];
      publish();
    },

    async revert(messageId) {
      const message = messages.find((m) => m.id === messageId);
      if (message?.role !== 'assistant' || store.isReadOnly()) return;
      try {
        await store.revert(message.turnId);
      } catch (error) {
        replace(messageId, (m) => ({ ...m, error: describeFailure(error), status: 'failed' }));
      }
      publish();
    },
    reveal: (block) => store.view?.reveal(block) ?? false,
    getSelection() {
      return store.view?.getSelection?.();
    },

    dispose() {
      generation += 1;
      running?.controller.abort();
      running = undefined;
      clearProposals();
      stopListening();
      if (notifyTimer !== undefined) {
        clearTimeout(notifyTimer);
        notifyTimer = undefined;
      }
      listeners.clear();
    },
  };
}
