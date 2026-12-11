import { parsePresentation } from '../parse';
import type { PresentationDocument } from '@extend-ai/react-pptx-model';
import { mergePackages } from './merge';
import type { ParsedPresentation } from '../types';
import { patchPackage, type ObjectEdit } from './package-edit';
import { indexPptxBlocks, pptxSlideId, type PptxTarget } from './read';
import { PptxProposal } from './proposal';
import {
  planPptxOps,
  requiresFreshModel,
  describeResult,
  PptxEditError,
  targetParagraph,
  type PptxOp,
  type PptxApplyResult,
  type PptxChange,
  type PptxOpError,
  type PptxBlockTarget,
  type PptxRefusalMode,
} from './ops';

export interface PptxViewContext {
  slide: number;
  selection: PptxBlockTarget[];
  visibleBlocks: string[];
}
export type PptxChangeOrigin = 'agent' | 'user' | 'undo' | 'redo' | 'revert' | 'rebase' | 'close';
export interface PptxChangeEvent {
  revision: number;
  origin: PptxChangeOrigin;
  group?: string | undefined;
  label?: string | undefined;
  previous: PresentationDocument;
  model: PresentationDocument;
  readonly touched: readonly string[];
}
export function diffPptxBlocks(previous: PresentationDocument, model: PresentationDocument) {
  const before = indexPptxBlocks(previous),
    after = indexPptxBlocks(model);
  function changedParts<T extends { id: string }>(old: T[], next: T[]) {
    const byId = new Map(next.map((part) => [part.id, part]));
    return new Set(
      old
        .filter((part) => JSON.stringify(part) !== JSON.stringify(byId.get(part.id)))
        .map((part) => part.id),
    );
  }
  const themes = changedParts(previous.themes, model.themes);
  const masters = changedParts(previous.masters, model.masters);
  const layouts = changedParts(previous.layouts, model.layouts);
  for (const m of previous.masters) if (m.themeId && themes.has(m.themeId)) masters.add(m.id);
  const designChanged = (block: PptxTarget['block']) => {
    const old = previous.slides[block.slide - 1]!,
      slide = model.slides[block.slide - 1];
    return (
      !!(old.layoutId && layouts.has(old.layoutId)) ||
      !!(old.masterId && masters.has(old.masterId)) ||
      JSON.stringify(old.comments) !== JSON.stringify(slide?.comments) ||
      old.timing?.sourceXml !== slide?.timing?.sourceXml ||
      old.transition?.sourceXml !== slide?.transition?.sourceXml
    );
  };
  const created: string[] = [],
    removed: string[] = [],
    changed: string[] = [];
  for (const [id, entry] of before) {
    const now = after.get(id);
    if (!now) removed.push(id);
    else if (
      JSON.stringify(entry.block) !== JSON.stringify(now.block) ||
      (entry.block.kind === 'slide' && designChanged(entry.block)) ||
      (entry.paragraph &&
        JSON.stringify(targetParagraph(entry)) !== JSON.stringify(targetParagraph(now))) ||
      (!entry.paragraph && entry.node?.editing?.sourceXml !== now.node?.editing?.sourceXml)
    )
      changed.push(id);
  }
  for (const id of after.keys()) if (!before.has(id)) created.push(id);
  return { created, removed, changed };
}
export interface PptxPackageEdit {
  bytes: Uint8Array;
  block: string;
  label: string;
  before: string;
  after: string;
  change?: PptxChange['change'];
}
export type PptxPackageTransform = (
  bytes: Uint8Array,
  signal?: AbortSignal,
) => PptxPackageEdit | Promise<PptxPackageEdit>;
export interface PptxSessionOptions {
  isReadOnly?: () => boolean;
  view?: {
    getContext(): string | PptxViewContext | undefined;
    select?(target: PptxBlockTarget): boolean;
    revealTarget?(target: PptxBlockTarget): boolean;
    getSelection?(): string | undefined;
    reveal(block: string): boolean;
  };
}
export interface PptxApplyOptions {
  expectedRevision?: number;
  onRefusal?: PptxRefusalMode;
  origin?: 'agent' | 'user';
  label?: string;
  group?: string;
  signal?: AbortSignal;
}
interface HistoryEntry {
  reverts?: string | undefined;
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
  private listeners = new Set<(event: PptxChangeEvent) => void>();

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
  wasReverted(group: string) {
    return (
      this.undoStack.some((entry) => entry.reverts === group) ||
      this.redoStack.some((entry) => entry.group === group)
    );
  }
  canRevert(group: string) {
    return (
      !this.closed &&
      !!group &&
      this.undoStack.some((entry) => entry.group === group) &&
      !this.undoStack.some((entry) => entry.reverts === group)
    );
  }
  subscribe(listener: (event: PptxChangeEvent) => void) {
    this.listeners.add(listener);
    return () => {
      this.listeners.delete(listener);
    };
  }
  close() {
    if (this.closed) return;
    this.closed = true;
    this.notify(this.getModel(), 'close');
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
  private notify(
    previous: PresentationDocument,
    origin: PptxChangeOrigin,
    group?: string,
    label?: string,
  ) {
    const model = this.getModel();
    let touched: string[] | undefined;
    const event: PptxChangeEvent = {
      previous,
      model,
      revision: this.revision,
      origin,
      group,
      label,
      get touched() {
        if (!touched) {
          const diff = diffPptxBlocks(previous, model);
          touched = [...diff.changed, ...diff.created, ...diff.removed];
        }
        return touched;
      },
    };
    for (const listener of this.listeners) listener(event);
  }
  private publish(state: Snapshot, origin: PptxChangeOrigin, group?: string, label?: string) {
    const previous = this.getModel();
    this.state = state;
    this.revision++;
    this.notify(previous, origin, group, label);
  }
  private commit(state: Snapshot, options: PptxApplyOptions, reverts?: string) {
    this.check(options);
    if (
      reverts ||
      !options.group ||
      this.undoStack.at(-1)?.group !== options.group ||
      this.redoStack.length
    ) {
      this.undoStack.push({ bytes: this.state.bytes, group: options.group, reverts });
      let size = this.undoStack.reduce((n, e) => n + e.bytes.length, 0);
      while (this.undoStack.length > 1 && (this.undoStack.length > 20 || size > 64 * 1024 * 1024))
        size -= this.undoStack.shift()!.bytes.length;
    }
    this.redoStack = [];
    this.publish(
      state,
      reverts ? 'revert' : (options.origin ?? 'agent'),
      options.group ?? reverts,
      options.label,
    );
  }
  private async applyOrdered(
    ops: readonly PptxOp[],
    options: PptxApplyOptions,
  ): Promise<PptxApplyResult> {
    const draft = new PptxAgentSession(this.state.bytes, this.state.parsed);
    const changes: PptxChange[] = [],
      refused: PptxOpError[] = [],
      results: PptxApplyResult['results'] = [];
    for (const [index, op] of ops.entries()) {
      this.check(options);
      try {
        const step = await draft.apply([op], {
          group: 'batch',
          ...(options.signal ? { signal: options.signal } : {}),
        });
        changes.push(...step.changes);
        results.push(...step.results.map((r) => ({ ...r, index })));
      } catch (error) {
        if (!(error instanceof PptxEditError)) throw error;
        const detail = { ...error.error, index };
        if (options.onRefusal !== 'skip') throw new PptxEditError(detail);
        refused.push(detail);
      }
    }
    if (changes.length) this.commit(draft.state, options);
    return {
      ok: true,
      touched: [...new Set(results.flatMap((r) => r.blocks))],
      revision: this.revision,
      changes,
      results,
      refused,
    };
  }
  apply(ops: readonly PptxOp[], options: PptxApplyOptions = {}): Promise<PptxApplyResult> {
    return this.enqueue(async () => {
      this.check(options);
      if (options.onRefusal !== undefined && !['abort', 'skip'].includes(options.onRefusal))
        throw new Error('Invalid refusal mode.');
      if (
        Array.isArray(ops) &&
        ops.length > 1 &&
        ops.length <= 100 &&
        ops.some((op) => requiresFreshModel(op?.op))
      )
        return this.applyOrdered(ops, options);
      const excluded = new Map<number, PptxOpError>();
      for (;;) {
        this.check(options);
        const { edits, changes } = planPptxOps(this.getModel(), ops, options.onRefusal, excluded);
        if (changes.length) {
          let bytes: Uint8Array;
          try {
            bytes = await patchPackage(this.state.bytes, edits, ops);
          } catch (error) {
            if (
              !(error instanceof PptxEditError) ||
              options.onRefusal !== 'skip' ||
              excluded.has(error.error.index)
            )
              throw error;
            excluded.set(error.error.index, error.error);
            continue;
          }
          this.check(options);
          const parsed = await parsePresentation(bytes);
          const oldBlocks = indexPptxBlocks(this.getModel());
          const updated = indexPptxBlocks(parsed.document);
          for (const change of changes) {
            const op = change.operation;
            if (op.op === 'addSlide' || op.op === 'duplicateSlide') {
              const slide = parsed.document.slides.find((s) => !oldBlocks.has(pptxSlideId(s)));
              if (!slide) throw new Error('The slide could not be created.');
              change.block = pptxSlideId(slide);
            } else if (
              change.change === 'created' &&
              [
                'addTextBox',
                'addShape',
                'addImage',
                'addChart',
                'addTable',
                'addConnector',
                'groupObjects',
              ].includes(op.op) &&
              !updated.get(change.block)?.node
            ) {
              throw new Error('The new object could not be read.');
            }
          }
          this.commit({ bytes, parsed }, options);
        }
        const results = edits.map(({ index, change }) =>
          describeResult(index, ops[index]!.op, change),
        );
        return {
          ok: true,
          touched: [...new Set(results.flatMap((r) => r.blocks))],
          revision: this.revision,
          changes,
          results,
          refused: [...excluded.values()].sort((a, b) => a.index - b.index),
        };
      }
    });
  }
  applyPackage(
    name: string,
    transform: PptxPackageTransform,
    options: PptxApplyOptions = {},
  ): Promise<PptxApplyResult> {
    return this.enqueue(async () => {
      this.check(options);
      const result = await transform(this.state.bytes.slice(), options.signal);
      this.check(options);
      if (
        !(result.bytes instanceof Uint8Array) ||
        !result.label ||
        !result.block ||
        typeof result.before !== 'string' ||
        typeof result.after !== 'string'
      )
        throw new Error('The editor must return PowerPoint bytes and a review description.');
      const bytes = new Uint8Array(result.bytes);
      const parsed = await parsePresentation(bytes);
      if (parsed.document.format !== 'pptx' || !parsed.document.slides.length)
        throw new Error('The editor did not return a PowerPoint presentation.');
      const { block, label, before, after, change = 'changed' } = result;
      if (!indexPptxBlocks(change === 'removed' ? this.getModel() : parsed.document).has(block))
        throw new Error('Unknown review target.');
      this.commit({ bytes, parsed }, options);
      return {
        ok: true,
        touched: [block],
        revision: this.revision,
        changes: [{ operation: { op: 'extension', name }, block, label, before, after, change }],
        results: [
          describeResult(0, 'extension', {
            operation: { op: 'extension', name },
            block,
            label,
            before,
            after,
            change,
          }),
        ],
        refused: [],
      };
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
      const bytes = await patchPackage(this.state.bytes, [{ index: 0, patches: [edit] }]);
      this.commit(
        { bytes, parsed: await parsePresentation(bytes) },
        { origin: 'user', ...options },
      );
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
      to.push({ bytes: this.state.bytes, group: entry.group, reverts: entry.reverts });
      from.pop();
      this.publish({ bytes: entry.bytes, parsed }, direction, entry.group ?? entry.reverts);
      return true;
    });
  }
  undo(group?: string) {
    return this.restore('undo', group);
  }
  redo() {
    return this.restore('redo');
  }

  revert(group: string, options: PptxApplyOptions = {}) {
    return this.enqueue(async () => {
      this.check(options);
      if (!this.canRevert(group)) return false;
      let bytes = this.state.bytes;
      for (let at = this.undoStack.length - 1; at >= 0; at--) {
        const entry = this.undoStack[at]!;
        if (entry.group !== group) continue;
        const after = this.undoStack[at + 1]?.bytes;
        bytes = after
          ? await mergePackages(after, entry.bytes, bytes, options.signal)
          : entry.bytes;
      }
      const parsed = await parsePresentation(bytes);
      this.commit({ bytes, parsed }, { ...options, origin: 'user' }, group);
      return true;
    });
  }
  createProposal(group?: string) {
    let base = this.state;
    const draft = new PptxAgentSession(base.bytes, base.parsed, {
      isReadOnly: () => this.isReadOnly(),
    });
    draft.revision = this.revision;
    const rebase = async (candidate: Snapshot, signal: AbortSignal) => {
      if (base === this.state) return candidate;
      const bytes = await mergePackages(base.bytes, candidate.bytes, this.state.bytes, signal);
      return { bytes, parsed: await parsePresentation(bytes) };
    };
    return new PptxProposal(
      draft,
      (signal, replay) =>
        this.enqueue(async () => {
          this.check({ signal });
          let candidate = draft;
          if (replay) {
            candidate = new PptxAgentSession(base.bytes, base.parsed);
            await replay(candidate);
          }
          const next = await rebase(candidate.state, signal);
          const diff = diffPptxBlocks(this.getModel(), next.parsed.document);
          this.commit(next, { signal, origin: 'user', ...(group ? { group } : {}) });
          return {
            ok: true as const,
            revision: this.revision,
            touched: [...diff.changed, ...diff.created, ...diff.removed],
          };
        }),
      (signal) =>
        this.enqueue(async () => {
          this.check({ signal });
          if (base === this.state) return;
          const next = await rebase(draft.state, signal);
          this.check({ signal });
          base = this.state;
          draft.publish(next, 'rebase');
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
