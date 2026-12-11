import { parsePresentation } from '../parse';
import type { ParsedPresentation } from '../types';
import { patchPackage, type ObjectEdit } from './package-edit';
import { indexPptxBlocks, pptxSlideId } from './read';
import { PptxProposal } from './proposal';
import { planPptxOps, type PptxOp } from './ops';

export interface PptxSessionOptions {
  isReadOnly?: () => boolean;
  view?: {
    getContext(): string | undefined;
    getSelection?(): string | undefined;
    reveal(block: string): boolean;
  };
}
export interface PptxApplyOptions {
  expectedRevision?: number;
  group?: string;
  signal?: AbortSignal;
}
interface HistoryEntry {
  bytes: Uint8Array;
  group?: string | undefined;
}
interface Snapshot {
  bytes: Uint8Array;
  parsed: ParsedPresentation;
}

export class PptxAgentSession {
  readonly view: PptxSessionOptions['view'];
  private state: Snapshot;
  private revision = 0;
  private closed = false;
  private tail: Promise<unknown> = Promise.resolve();
  private undoStack: HistoryEntry[] = [];
  private redoStack: HistoryEntry[] = [];
  private listeners = new Set<() => void>();

  constructor(
    bytes: Uint8Array,
    parsed: ParsedPresentation,
    private options: PptxSessionOptions = {},
  ) {
    this.state = { bytes: new Uint8Array(bytes), parsed };
    this.view = options.view;
  }
  getModel() {
    return this.state.parsed.document;
  }
  getParsed() {
    return this.state.parsed;
  }
  getRevision() {
    return this.revision;
  }
  async whenIdle() {
    await this.tail;
  }
  async exportBytes() {
    await this.tail;
    return this.state.bytes.slice();
  }
  isReadOnly() {
    return this.closed || this.getModel().format !== 'pptx' || !!this.options.isReadOnly?.();
  }
  canUndo(group?: string) {
    return this.undoStack.length > 0 && (!group || this.undoStack.at(-1)?.group === group);
  }
  canRedo() {
    return this.redoStack.length > 0;
  }
  subscribe(listener: () => void) {
    this.listeners.add(listener);
    return () => {
      this.listeners.delete(listener);
    };
  }
  close() {
    this.closed = true;
    for (const listener of this.listeners) listener();
    this.listeners.clear();
    this.undoStack = [];
    this.redoStack = [];
  }

  private check(options: PptxApplyOptions) {
    options.signal?.throwIfAborted();
    if (this.isReadOnly()) throw new Error('The presentation is read only.');
    if (options.expectedRevision !== undefined && options.expectedRevision !== this.revision)
      throw new Error('The presentation changed. Read it again before editing.');
  }
  private enqueue<T>(run: () => Promise<T>) {
    const result = this.tail.then(run);
    this.tail = result.catch(() => {});
    return result;
  }
  private publish(state: Snapshot) {
    this.state = state;
    this.revision++;
    for (const listener of this.listeners) listener();
  }
  private commit(state: Snapshot, options: PptxApplyOptions) {
    this.check(options);
    if (!options.group || this.undoStack.at(-1)?.group !== options.group || this.redoStack.length) {
      this.undoStack.push({ bytes: this.state.bytes, group: options.group });
      let size = this.undoStack.reduce((n, e) => n + e.bytes.length, 0);
      while (this.undoStack.length > 1 && (this.undoStack.length > 20 || size > 64 * 1024 * 1024))
        size -= this.undoStack.shift()!.bytes.length;
    }
    this.redoStack = [];
    this.publish(state);
  }
  apply(ops: readonly PptxOp[], options: PptxApplyOptions = {}) {
    return this.enqueue(async () => {
      this.check(options);
      const { patches, changes } = planPptxOps(this.getModel(), ops);
      if (patches.length) {
        const bytes = await patchPackage(this.state.bytes, patches);
        const parsed = await parsePresentation(bytes);
        const oldBlocks = indexPptxBlocks(this.getModel());
        const created = [...indexPptxBlocks(parsed.document).values()].filter(
          (entry) =>
            !entry.paragraph && entry.block.kind === 'shape' && !oldBlocks.has(entry.block.id),
        );
        for (const change of changes) {
          if (change.change !== 'created') continue;
          if (!change.block) change.block = pptxSlideId(parsed.document.slides.at(-1)!);
          else {
            const at = created.findIndex((entry) => entry.block.id.startsWith(change.block + '/'));
            if (at >= 0) change.block = created.splice(at, 1)[0]!.block.id;
          }
        }
        this.commit({ bytes, parsed }, options);
      }
      return { revision: this.revision, changes };
    });
  }
  editObject(edit: ObjectEdit, options: PptxApplyOptions = {}) {
    return this.enqueue(async () => {
      this.check(options);
      if (
        ![...indexPptxBlocks(this.getModel()).values()].some(
          (entry) =>
            entry.node === edit.node &&
            entry.node.sourcePart === this.getModel().slides[entry.block.slide - 1]?.sourcePart,
        )
      )
        throw new Error('The selected object changed. Select it again.');
      const bytes = await patchPackage(this.state.bytes, [edit]);
      this.commit({ bytes, parsed: await parsePresentation(bytes) }, options);
    });
  }
  private restore(direction: 'undo' | 'redo', group?: string) {
    return this.enqueue(async () => {
      this.check({});
      const from = direction === 'undo' ? this.undoStack : this.redoStack;
      const to = direction === 'undo' ? this.redoStack : this.undoStack;
      const entry = from.at(-1);
      if (!entry || (group && group !== entry.group)) return false;
      const parsed = await parsePresentation(entry.bytes);
      this.check({});
      to.push({ bytes: this.state.bytes, group: entry.group });
      from.pop();
      this.publish({ bytes: entry.bytes, parsed });
      return true;
    });
  }
  undo(group?: string) {
    return this.restore('undo', group);
  }
  redo() {
    return this.restore('redo');
  }

  createProposal(group?: string) {
    const revision = this.revision;
    const draft = new PptxAgentSession(this.state.bytes, this.state.parsed, {
      isReadOnly: () => this.isReadOnly(),
    });
    draft.revision = revision;
    return new PptxProposal(draft, (signal, replay) =>
      this.enqueue(async () => {
        const options = { expectedRevision: revision, ...(group ? { group } : {}), signal };
        this.check(options);
        if (!replay) return this.commit(draft.state, options);
        const selected = new PptxAgentSession(this.state.bytes, this.state.parsed);
        await replay(selected);
        this.commit(selected.state, options);
      }),
    );
  }
}

export function createPptxSession(
  bytes: Uint8Array,
  parsed: ParsedPresentation,
  options?: PptxSessionOptions,
) {
  return new PptxAgentSession(bytes, parsed, options);
}
export async function openPptxSession(bytes: Uint8Array, options?: PptxSessionOptions) {
  const input = new Uint8Array(bytes);
  return createPptxSession(input, await parsePresentation(input), options);
}
