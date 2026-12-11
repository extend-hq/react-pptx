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
