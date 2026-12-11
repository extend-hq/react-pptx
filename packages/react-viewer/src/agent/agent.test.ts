// @vitest-environment node
import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { unzipSync } from 'fflate/browser';
import {
  callAgentTool,
  createPptxAgent,
  findInPptx,
  listAgentTools,
  openPptxSession,
  readPptx,
  setWasmSource,
} from './index';

const bytes = new Uint8Array(
  readFileSync(new URL('../../../../tests/fixtures/generated/viewer-smoke.pptx', import.meta.url)),
);
setWasmSource(
  new Uint8Array(readFileSync(new URL('../../../wasm/pkg/pptx_wasm_bg.wasm', import.meta.url))),
);

describe('presentation agent', () => {
  it('uses one transaction for shape and cell edits and preserves untouched parts', async () => {
    const session = await openPptxSession(bytes);
    const blocks = readPptx(session.getModel(), { slide: 2 }).blocks;
    const para = blocks.find((b) => b.id.includes('/r1c1/p1') && b.editable)!;
    const shape = blocks.find((b) => b.kind === 'shape' && b.editable)!;
    const bounds = { ...shape.bounds!, x: 45000 };
    const tools = createPptxAgent(session).tools;
    expect(listAgentTools(tools).tools.map((t) => t.name)).toEqual([
      'pptx_read',
      'pptx_find',
      'pptx_edit',
    ]);
    const edit = (revision: number, ops: unknown[]) =>
      callAgentTool(tools, 'pptx_edit', { revision, ops }, { turnId: 'turn' });
    expect(
      (
        await edit(0, [
          { op: 'setText', block: para.id, text: 'Updated label' },
          { op: 'setBounds', block: shape.id, bounds },
        ])
      ).isError,
    ).toBeFalsy();
    expect(
      (await edit(1, [{ op: 'replaceText', block: para.id, find: 'Updated', replace: 'Checked' }]))
        .isError,
    ).toBeFalsy();
    const saved = await session.exportBytes();
    const reopened = await openPptxSession(saved);
    expect(
      findInPptx(reopened.getModel(), 'Checked label').matches.some((m) => m.block === para.id),
    ).toBe(true);
    expect(
      readPptx(reopened.getModel(), { slide: 2 }).blocks.find((b) => b.id === shape.id)?.bounds,
    ).toEqual(bounds);
    const originalParts = unzipSync(bytes),
      updatedParts = unzipSync(saved);
    const touchedPart = session.getModel().slides[1]!.sourcePart!;
    expect(Object.keys(updatedParts).sort()).toEqual(Object.keys(originalParts).sort());
    for (const part of Object.keys(originalParts).filter((p) => p !== touchedPart))
      expect(Buffer.compare(originalParts[part]!, updatedParts[part]!)).toBe(0);
    expect(await session.undo('turn')).toBe(true);
    expect(Buffer.compare(await session.exportBytes(), bytes)).toBe(0);
    expect(session.canUndo()).toBe(false);
    expect(await session.redo()).toBe(true);
    expect(Buffer.compare(await session.exportBytes(), saved)).toBe(0);
  });

  it('rejects stale, invalid and concurrent batches without partial writes', async () => {
    const session = await openPptxSession(bytes);
    const target = readPptx(session.getModel()).blocks.find(
      (b) => b.kind === 'paragraph' && b.editable,
    )!;
    const op = { op: 'setText' as const, block: target.id, text: 'A new title' };
    await expect(session.apply([op, { ...op, block: 'missing' }])).rejects.toThrow();
    expect(session.getRevision()).toBe(0);
    const results = await Promise.allSettled([
      session.apply([op], { expectedRevision: 0 }),
      session.apply([{ ...op, text: 'Overwritten' }], { expectedRevision: 0 }),
    ]);
    expect(results.map((r) => r.status)).toEqual(['fulfilled', 'rejected']);
    expect(session.getRevision()).toBe(1);
    expect(
      (
        await callAgentTool(createPptxAgent(session).tools, 'pptx_edit', {
          revision: 1,
          ops: [{ op: 'setBounds', block: target.id, bounds: {} }],
        })
      ).isError,
    ).toBe(true);
    expect(session.getRevision()).toBe(1);
  });

  it('reviews, accepts or discards changes without losing later edits or bypassing read only', async () => {
    let locked = false;
    const session = await openPptxSession(bytes, { isReadOnly: () => locked });
    const { id } = readPptx(session.getModel()).blocks.find(
      (b) => b.kind === 'paragraph' && b.editable,
    )!;
    const edit = (text: string) => ({ op: 'setText' as const, block: id, text });
    const kit = createPptxAgent(session, { edits: 'propose', turnId: 'review' });
    await session.apply([edit('Original')]);
    const propose = async (text: string) => {
      const reply = await callAgentTool(kit.tools, 'pptx_edit', {
        revision: session.getRevision(),
        ops: [edit(text)],
      });
      expect(reply.isError).toBeFalsy();
      return kit.getProposal()!;
    };
    const first = await propose('Proposed');
    expect(findInPptx(first.getModel(), 'Proposed').total).toBeGreaterThan(0);
    expect(findInPptx(session.getModel(), 'Proposed').total).toBe(0);
    first.discard();
    const stale = await propose('Older');
    await session.apply([edit('User change')]);
    await expect(stale.accept()).rejects.toThrow(/changed/);
    stale.discard();
    const last = await propose('Accepted');
    locked = true;
    await expect(last.accept()).rejects.toThrow(/read only/);
    expect(createPptxAgent(session).tools.map((t) => t.name)).toEqual(['pptx_read', 'pptx_find']);
    locked = false;
    await last.accept();
    expect(session.canUndo('review')).toBe(true);
    await session.undo();
    expect(findInPptx(session.getModel(), 'User change').total).toBeGreaterThan(0);
  });

  it('round trips a new slide with text, layout and slide order', async () => {
    const session = await openPptxSession(bytes);
    const before = session.getModel().slides;
    await session.apply([{ op: 'addSlide', layoutFrom: 1 }]);
    expect(session.getModel().slides).toHaveLength(3);
    expect(session.getModel().slides[2]!.layoutId).toBe(before[0]!.layoutId);
    const added = await session.apply([
      {
        op: 'addTextBox',
        slide: 3,
        text: 'Takeaways\nNext steps',
        bounds: { x: 100000, y: 200000, width: 1000000, height: 500000 },
      },
    ]);
    await session.apply([{ op: 'moveSlide', slide: 3, to: 1 }]);
    const reopened = await openPptxSession(await session.exportBytes());
    const box = readPptx(reopened.getModel(), { slide: 1 }).blocks.find(
      (b) => b.id === added.changes[0]!.block,
    );
    expect(box?.kind).toBe('shape');
    expect(findInPptx(reopened.getModel(), 'Takeaways').matches[0]?.slide).toBe(1);
    expect(
      reopened
        .getModel()
        .slides.slice(1)
        .map((s) => s.sourcePart),
    ).toEqual(before.map((s) => s.sourcePart));
  });
});

describe('reviewing individual edits', () => {
  const bounds = { x: 250000, y: 100000, width: 3750000, height: 600000 };
  const box = (text: string, slide = 1) => ({ op: 'addTextBox' as const, slide, text, bounds });

  it('selects real changes across calls and publishes exactly one undoable revision', async () => {
    const session = await openPptxSession(bytes);
    const proposal = session.createProposal('review');
    const para = readPptx(session.getModel()).blocks.find(
      (b) => b.kind === 'paragraph' && b.editable,
    )!;
    const edit = { op: 'setText' as const, block: para.id, text: para.text };
    await proposal.apply([edit, box('Excluded heading'), box('Included heading')]);
    proposal.setSelected(0, false);
    await proposal.apply([{ ...edit, text: 'Included paragraph' }]);
    expect(proposal.getSnapshot().selected).toEqual([1, 2]);
    expect(proposal.getSnapshot().edits).toHaveLength(3);
    await expect(proposal.accept({ only: [-1] })).rejects.toThrow();
    await expect(proposal.accept({ only: [] })).rejects.toThrow();
    expect(session.canUndo()).toBe(false);
    await proposal.accept();
    expect(proposal.getSnapshot()).toMatchObject({ status: 'accepted', acceptedIndices: [1, 2] });
    const saved = await openPptxSession(await session.exportBytes());
    expect(findInPptx(saved.getModel(), 'Excluded heading').total).toBe(0);
    expect(findInPptx(saved.getModel(), 'Included heading').total).toBe(1);
    expect(findInPptx(saved.getModel(), 'Included paragraph').total).toBe(1);
    expect(session.getRevision()).toBe(1);
    expect(await session.undo('review')).toBe(true);
    expect(Buffer.compare(await session.exportBytes(), bytes)).toBe(0);
  });

  it('keeps created targets distinct when partial replay reuses an id', async () => {
    const session = await openPptxSession(bytes);
    const proposal = session.createProposal();
    const boxes = await proposal.apply([box('First box'), box('Second box')]);
    const rename = (index: number, text: string) => ({
      op: 'setText' as const,
      block: boxes.changes[index]!.block + '/p1',
      text,
    });
    await proposal.apply([rename(0, 'First revision'), rename(1, 'Second revision')]);
    await expect(proposal.accept({ only: [1, 2] })).rejects.toThrow(/depends/);
    expect(proposal.getStatus()).toBe('open');
    expect(session.getRevision()).toBe(0);
    await proposal.accept({ only: [1, 3] });
    expect(findInPptx(session.getModel(), 'Second revision').total).toBe(1);
    expect(findInPptx(session.getModel(), 'First revision').total).toBe(0);
  });

  it('pins slide identity and refuses text that depended on an excluded edit', async () => {
    const session = await openPptxSession(bytes);
    const proposal = session.createProposal();
    await proposal.apply([{ op: 'moveSlide', slide: 2, to: 1 }]);
    const added = await proposal.apply([box('Pinned box')]);
    const block = added.changes[0]!.block + '/p1';
    await proposal.apply([
      { op: 'setText', block, text: 'Intermediate' },
      { op: 'setText', block, text: 'Final' },
    ]);
    await expect(proposal.accept({ only: [1, 3] })).rejects.toThrow(/depends/);
    expect(session.canUndo()).toBe(false);
    await proposal.accept({ only: [1] });
    expect(findInPptx(session.getModel(), 'Pinned box').matches[0]?.slide).toBe(2);
  });

  it('leaves live bytes intact on stale or discarded partial acceptance', async () => {
    const session = await openPptxSession(bytes);
    const proposal = session.createProposal();
    await proposal.apply([box('Draft one'), box('Draft two')]);
    const committing = proposal.accept({ only: [0] });
    proposal.discard();
    await expect(committing).rejects.toThrow();
    expect(session.getRevision()).toBe(0);
    const stale = session.createProposal();
    await stale.apply([box('Draft three'), box('Draft four')]);
    await session.apply([box('Manual change')]);
    await expect(stale.accept({ only: [1] })).rejects.toThrow(/changed/);
    expect(session.getRevision()).toBe(1);
  });
});

describe('live presentation edits', () => {
  it('previews a streamed cell rewrite without touching the saved package and commits once', async () => {
    const session = await openPptxSession(bytes);
    const cell = readPptx(session.getModel(), { slide: 2 }).blocks.find(
      (b) => b.id.includes('/r1c1/p1') && b.editable,
    )!;
    const kit = createPptxAgent(session, { streaming: true });
    const live = kit.stream!;
    const id = 'call';
    const input = { revision: 0, ops: [{ op: 'setText', block: cell.id, text: 'Live text here' }] };
    const raw = JSON.stringify(input);
    const at = raw.indexOf('here');
    live.handle({ type: 'tool-start', name: 'pptx_edit', id });
    for (const delta of raw.slice(0, at)) live.handle({ type: 'tool-input-delta', id, delta });
    live.flush();
    expect(live.getWriting()[0]?.blocks).toEqual([cell.id]);
    expect(findInPptx(live.getPreview()!, 'Live text').matches[0]?.block).toBe(cell.id);
    expect(findInPptx(session.getModel(), 'Live text').total).toBe(0);
    expect(session.canUndo()).toBe(false);
    expect(Buffer.compare(await session.exportBytes(), bytes)).toBe(0);
    live.handle({ type: 'tool-input', id, input });
    const [first, second] = await Promise.all([
      kit.callTool('pptx_edit', input, id),
      kit.callTool('pptx_edit', input, id),
    ]);
    expect(first.isError).toBeFalsy();
    expect(second).toEqual(first);
    expect(session.getRevision()).toBe(1);
    expect(live.getPreview()).toBeUndefined();
    expect(findInPptx(session.getModel(), 'Live text here').total).toBe(1);
    live.settle();
  });

  it('streams quoted replacements across split escapes and drops stale previews', async () => {
    const session = await openPptxSession(bytes);
    const block = readPptx(session.getModel()).blocks.find(
      (b) => b.kind === 'paragraph' && b.editable,
    )!.id;
    await session.apply([{ op: 'setText', block, text: 'Start old end' }]);
    const additions: string[] = [];
    const kit = createPptxAgent(session, {
      streaming: true,
      onStreamText: (addition) => additions.push(addition.text),
    });
    const live = kit.stream!;
    const id = 'replace';
    live.handle({ type: 'tool-start', name: 'pptx_edit', id });
    const delta = (delta: string) => {
      live.handle({ type: 'tool-input-delta', id, delta });
      live.flush();
    };
    const input = { revision: 1, ops: [{ op: 'replaceText', block, find: 'old', replace: 'new' }] };
    delta(JSON.stringify(input).split('"new"')[0]! + '"new \\ud83d');
    expect(findInPptx(live.getPreview()!, 'Start new  end').total).toBeGreaterThan(0);
    delta('\\ude80');
    expect(additions.join('')).toBe('new 🚀');
    expect(findInPptx(live.getPreview()!, 'Start new 🚀 end').total).toBeGreaterThan(0);
    live.settle();
    expect(live.getPreview()).toBeUndefined();
    expect(findInPptx(session.getModel(), 'Start old end').total).toBeGreaterThan(0);
  });

  it('cleans up incomplete text boxes on abandonment, invalid input, abort and stale reads', async () => {
    const session = await openPptxSession(bytes);
    const controller = new AbortController();
    const kit = createPptxAgent(session, { streaming: true, signal: controller.signal });
    const live = kit.stream!;
    const op = {
      op: 'addTextBox' as const,
      slide: 1,
      bounds: { x: 30000, y: 30000, width: 3400000, height: 550000 },
      text: 'Streaming title',
    };
    const begin = (id: string, revision = 0) => {
      live.handle({ type: 'tool-start', name: 'pptx_edit', id });
      live.handle({
        type: 'tool-input-delta',
        id,
        delta: JSON.stringify({ revision, ops: [op] }).split('title')[0]!,
      });
      live.flush();
    };
    begin('old', 9);
    expect(live.getPreview()).toBeUndefined();
    begin('abandon');
    expect(findInPptx(live.getPreview()!, 'Streaming').total).toBeGreaterThan(0);
    live.handle({ type: 'tool-abandoned', id: 'abandon' });
    expect(live.getPreview()).toBeUndefined();
    begin('abandon');
    expect(live.getPreview()).toBeUndefined();
    expect((await kit.callTool('pptx_edit', { revision: 0, ops: [op] }, 'abandon')).isError).toBe(
      true,
    );
    expect(session.getRevision()).toBe(0);
    begin('invalid');
    expect((await kit.callTool('pptx_edit', { revision: 0, ops: [] }, 'invalid')).isError).toBe(
      true,
    );
    expect(live.getWriting()).toEqual([]);
    begin('pending');
    await session.apply([{ ...op, text: 'User change' }]);
    expect(live.getPreview()).toBeUndefined();
    begin('stop', 1);
    expect(live.getPreview()).toBeDefined();
    controller.abort();
    expect(live.getPreview()).toBeUndefined();
    expect((await kit.callTool('pptx_edit', { revision: 1, ops: [op] }, 'stop')).isError).toBe(
      true,
    );
    expect(session.getRevision()).toBe(1);
    expect(createPptxAgent(session, { streaming: true, edits: 'propose' }).stream).toBeUndefined();
    expect(createPptxAgent(session, { streaming: true, readOnly: true }).stream).toBeUndefined();
  });
});
