import { requiresFreshModel } from './ops';
import { mergePackages } from './merge';
import type { PptxApplyOptions, PptxAgentSession, PptxPackageTransform } from './session';
import type { PptxChange, PptxOp } from './ops';
import { pptxSlideId } from './read';

export type PptxProposalEdit = Omit<PptxChange, 'operation'> & {
  operation: PptxOp | { op: 'extension'; name: string };
};
export interface PptxProposalSnapshot {
  status: 'open' | 'accepting' | 'accepted' | 'discarded';
  edits: readonly PptxProposalEdit[];
  selected: readonly number[];
  acceptedIndices: readonly number[];
}

export interface PptxProposalAcceptOptions {
  /** Zero-based positions among the edits shown for review. */
  only?: readonly number[];
}

type Replay = (session: PptxAgentSession) => Promise<void>;
interface Batch {
  edits: PptxChange[];
  slides: string[];
  replay?: Replay | undefined;
}

function dependency(index: number) {
  return new Error(
    `Edit ${index + 1} depends on an excluded change. Include the earlier edit or exclude this one.`,
  );
}

// Resolve positions by identity. A partial replay can allocate different ids to new objects.
async function replaySelection(
  session: PptxAgentSession,
  batches: Batch[],
  included: Set<number>,
  signal: AbortSignal,
) {
  const created = new Map<string, string>();
  const shifted = new Map<string, number>();
  const changedTables = new Set<string>();
  const reassigned = new Set<string>();
  const addedPlaceholders = new Set<string>();
  let offset = 0;
  for (const batch of batches) {
    const slides = session.getModel().slides.map(pptxSlideId);
    const selected = batch.edits
      .map((edit, i) => ({ edit, index: offset + i }))
      .filter(({ index }) => included.has(index));
    batch.edits.forEach((edit, i) => {
      if (included.has(offset + i)) return;
      const op = edit.operation;
      if (/^(insertTable|deleteTable|mergeTable|splitTable)/.test(op.op))
        changedTables.add(edit.block);
      if (op.op === 'setSlideLayout') reassigned.add(edit.block);
      if (op.op === 'addPlaceholder') addedPlaceholders.add(op.scope);
      if (
        ['deleteParagraph', 'insertParagraphs', 'splitParagraph', 'joinParagraphs'].includes(
          edit.operation.op,
        )
      ) {
        const path = edit.block.slice(0, edit.block.lastIndexOf('/p'));
        const start = Number(edit.block.slice(path.length + 2));
        shifted.set(path, Math.min(start, shifted.get(path) ?? Infinity));
      }
      if (edit.change === 'created') {
        for (const id of edit.blocks ?? [edit.block]) created.set(id, '');
      }
    });
    offset += batch.edits.length;
    if (!selected.length) continue;
    if (batch.replay) {
      await batch.replay(session);
      continue;
    }
    const ops = selected.map(({ edit, index }): PptxOp => {
      const op = edit.operation;
      const resolve = (id: string) => {
        if (changedTables.has(id.split('/r')[0]!)) throw dependency(index);
        const path = id.slice(0, id.lastIndexOf('/p'));
        if (Number(id.slice(path.length + 2)) >= (shifted.get(path) ?? Infinity))
          throw dependency(index);
        const parts = id.split('/');
        while (parts.length) {
          const original = parts.join('/');
          const current = created.get(original);
          if (current === '') throw dependency(index);
          if (current) return current + id.slice(original.length);
          parts.pop();
        }
        return id;
      };
      const slide = (position: number) => {
        const number = slides.indexOf(resolve(batch.slides[position - 1]!)) + 1;
        if (!number) throw dependency(index);
        return number;
      };
      if (op.op === 'extension') throw dependency(index);
      if (op.op === 'joinParagraphs')
        return { ...op, block: resolve(op.block), next: resolve(op.next) };
      if (
        reassigned.has(edit.block) &&
        ['setLayout', 'setMaster', 'setTheme', 'setPlaceholder', 'addPlaceholder'].includes(op.op)
      )
        throw dependency(index);
      if (op.op === 'setPlaceholder' && addedPlaceholders.has(op.scope)) throw dependency(index);
      if (op.op === 'setHyperlink' && op.targetSlide !== undefined)
        return { ...op, block: resolve(op.block), targetSlide: slide(op.targetSlide) };
      if (op.op === 'setAnimations')
        return {
          ...op,
          slide: slide(op.slide),
          animations: op.animations.map((e) => ({ ...e, block: resolve(e.block) })),
        };
      if (op.op === 'setConnector')
        return { ...op, block: resolve(op.block), blocks: op.blocks.map(resolve) };
      if (op.op === 'addImage')
        return {
          ...op,
          slide: slide(op.slide),
          ...(op.sourceBlock ? { sourceBlock: resolve(op.sourceBlock) } : {}),
        };
      if (op.op === 'replaceImage')
        return {
          ...op,
          block: resolve(op.block),
          ...(op.sourceBlock ? { sourceBlock: resolve(op.sourceBlock) } : {}),
        };
      if ('blocks' in op) return { ...op, blocks: op.blocks.map(resolve) };
      if ('slide' in op && op.op !== 'moveSlide') return { ...op, slide: slide(op.slide) };
      if (op.op === 'addSlide')
        return { ...op, layoutFrom: slide(op.layoutFrom ?? batch.slides.length) };
      if (op.op === 'moveSlide') {
        if (slide(op.slide) !== op.slide || slide(op.to) !== op.to) throw dependency(index);
        return op;
      }
      return { ...op, block: resolve(op.block) };
    });
    const { changes } = await session.apply(ops, { signal });
    for (const [i, { edit, index }] of selected.entries()) {
      const actual = changes[i];
      if (
        !actual ||
        actual.change !== edit.change ||
        actual.operation.op !== edit.operation.op ||
        (edit.change !== 'created' &&
          (actual.before !== edit.before || actual.after !== edit.after))
      ) {
        throw dependency(index);
      }
      if (edit.change === 'created') {
        const blocks = actual.blocks ?? [actual.block];
        (edit.blocks ?? [edit.block]).forEach((block, n) => created.set(block, blocks[n]!));
      }
    }
  }
}

export class PptxProposal {
  private controller = new AbortController();
  private snapshot: PptxProposalSnapshot = {
    status: 'open',
    edits: [],
    selected: [],
    acceptedIndices: [],
  };
  private batches: Batch[] = [];
  private slides: string[];
  private pending = 0;
  private listeners = new Set<() => void>();

  constructor(
    private draft: PptxAgentSession,
    private commit: (
      signal: AbortSignal,
      replay?: Replay,
    ) => Promise<{ ok: true; revision: number; touched: string[] }>,
    private refreshDraft: (signal: AbortSignal) => Promise<void>,
  ) {
    this.slides = draft.getModel().slides.map(pptxSlideId);
  }
  subscribe = (listener: () => void) => {
    this.listeners.add(listener);
    return () => {
      this.listeners.delete(listener);
    };
  };
  getSnapshot = () => this.snapshot;
  private publish(update: Partial<PptxProposalSnapshot>) {
    this.snapshot = { ...this.snapshot, ...update };
    for (const listener of this.listeners) listener();
  }
  private finish(update: Partial<PptxProposalSnapshot>) {
    this.draft.close();
    this.batches = [];
    this.publish(update);
    this.listeners.clear();
  }
  get status() {
    return this.snapshot.status;
  }
  get preview() {
    return this.draft.getModel();
  }
  get ops(): readonly PptxProposalEdit['operation'][] {
    return this.snapshot.edits.map((edit) => edit.operation);
  }
  get touched(): readonly string[] {
    return [...new Set(this.snapshot.edits.flatMap((edit) => edit.blocks ?? [edit.block]))];
  }
  add(ops: readonly PptxOp[], options: PptxApplyOptions = {}) {
    return this.apply(ops, options);
  }
  async refresh() {
    await this.rebase();
    return { ok: true as const, preview: this.preview, touched: this.touched };
  }
  getModel() {
    return this.draft.getModel();
  }
  getRevision() {
    return this.draft.getRevision();
  }
  getEdits() {
    return this.snapshot.edits;
  }
  getStatus() {
    return this.snapshot.status;
  }
  setSelected(index: number, selected: boolean) {
    const current = this.snapshot;
    if (
      current.status !== 'open' ||
      !Number.isInteger(index) ||
      !current.edits[index] ||
      current.selected.includes(index) === selected
    )
      return;
    this.publish({
      selected: selected
        ? [...current.selected, index].sort((a, b) => a - b)
        : current.selected.filter((i) => i !== index),
    });
  }
  async rebase() {
    if (this.getStatus() !== 'open' || this.pending)
      throw new Error('The proposal is busy or closed.');
    this.pending++;
    try {
      await this.refreshDraft(this.controller.signal);
      this.slides = this.getModel().slides.map(pptxSlideId);
      this.publish({});
    } finally {
      this.pending--;
    }
  }
  private record(changes: PptxChange[], replay?: Replay, requested?: PptxOp[]) {
    if (!changes.length) return;
    if (changes.length > 1 && changes.some((c) => requiresFreshModel(c.operation.op))) {
      const slides = this.slides.slice();
      for (const edit of structuredClone(changes)) {
        this.batches.push({ edits: [edit], slides: slides.slice() });
        const op = edit.operation;
        if (op.op === 'addSlide') slides.push(edit.block);
        if (op.op === 'duplicateSlide') slides.splice(op.slide, 0, edit.block);
        if (op.op === 'deleteSlide') slides.splice(op.slide - 1, 1);
        if (op.op === 'moveSlide') slides.splice(op.to - 1, 0, slides.splice(op.slide - 1, 1)[0]!);
      }
    } else this.batches.push({ edits: structuredClone(changes), slides: this.slides, replay });
    this.slides = this.getModel().slides.map(pptxSlideId);
    const { edits, selected } = this.snapshot;
    this.publish({
      edits: [
        ...edits,
        ...structuredClone(changes).map((edit, i) => ({
          ...edit,
          operation: requested?.[i] ?? edit.operation,
        })),
      ],
      selected: [...selected, ...changes.map((_, i) => i + edits.length)],
    });
  }
  async applyPackage(
    name: string,
    transform: PptxPackageTransform,
    options: PptxApplyOptions = {},
  ) {
    if (this.getStatus() !== 'open') throw new Error('This proposal is closed.');
    this.pending++;
    try {
      let replay: Replay | undefined;
      const result = await this.draft.applyPackage(
        name,
        async (input, signal) => {
          const base = input.slice();
          const output = await transform(input, signal);
          const saved = { ...output, bytes: new Uint8Array(output.bytes) };
          replay = async (session) => {
            await session.applyPackage(
              name,
              async (current, abort) => ({
                ...saved,
                bytes: await mergePackages(base, saved.bytes, current, abort),
              }),
              { signal: this.controller.signal },
            );
          };
          return saved;
        },
        options,
      );
      this.record(result.changes, replay);
      return result;
    } finally {
      this.pending--;
    }
  }
  async apply(ops: readonly PptxOp[], options: PptxApplyOptions = {}) {
    if (this.getStatus() !== 'open') throw new Error('This proposal is closed.');
    this.pending++;
    try {
      const requested = structuredClone(ops);
      const result = await this.draft.apply(requested, options);
      this.record(
        result.changes,
        undefined,
        result.results.filter((r) => r.blocks.length).map((r) => requested[r.index]!),
      );
      return result;
    } finally {
      this.pending--;
    }
  }
  async accept({ only = this.snapshot.selected }: PptxProposalAcceptOptions = {}) {
    if (this.getStatus() !== 'open' || !only.length || this.pending)
      throw new Error('No ready edits to accept.');
    const included = new Set(only);
    const indices = this.snapshot.edits.map((_, i) => i).filter((i) => included.has(i));
    if (indices.length !== only.length) throw new Error('Invalid edit selection.');
    this.publish({ status: 'accepting' });
    const { signal } = this.controller;
    try {
      const result = await this.commit(
        signal,
        indices.length === this.snapshot.edits.length
          ? undefined
          : (session) => replaySelection(session, this.batches, included, signal),
      );
      this.finish({ status: 'accepted', acceptedIndices: indices, selected: indices });
      return result;
    } catch (error) {
      if (!signal.aborted) this.publish({ status: 'open' });
      throw error;
    }
  }
  discard() {
    if (this.getStatus() === 'accepted' || this.getStatus() === 'discarded') return;
    this.controller.abort();
    this.finish({ status: 'discarded', selected: [] });
  }
}

export function createPptxProposal(session: PptxAgentSession, group?: string) {
  return session.createProposal(group);
}
