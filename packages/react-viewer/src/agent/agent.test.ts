// @vitest-environment node
import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate/browser';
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
    proposal.setSelected(1, false);
    proposal.setSelected(2, false);
    await expect(proposal.accept()).rejects.toThrow(/Select at least one/);
    for (const only of [[], [-1], [1, 3], [0.5]]) {
      await expect(proposal.accept({ only })).rejects.toThrow();
    }
    expect(proposal.status).toBe('open');
    proposal.setSelected(1, true);
    proposal.setSelected(2, true);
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
    proposal.setSelected(1, false);
    await proposal.accept({ only: [3, 1, 1] });
    expect(proposal.getSnapshot().acceptedIndices).toEqual([1, 3]);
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

describe('presentation editing primitives', () => {
  const box = (text: string, x = 100000, y = 100000) => ({
    op: 'addTextBox' as const,
    slide: 1,
    text,
    bounds: { x, y, width: 500000, height: 350000 },
  });
  const load = async (session: Awaited<ReturnType<typeof openPptxSession>>) =>
    openPptxSession(await session.exportBytes());
  it('round trips a styled shape, quoted text and paragraph operations', async () => {
    const session = await openPptxSession(bytes);
    const result = await session.apply([
      {
        ...box('Draft report'),
        op: 'addShape',
        preset: 'ellipse',
        fill: '#112233',
        stroke: '336699',
        style: { fontSizePt: 20 },
      },
    ]);
    const shape = result.changes[0]!.block;
    const block = shape + '/p1';
    await session.apply([{ op: 'setShapeStyle', block: shape, fill: 'AADD44', stroke: 'BA0022' }]);
    await session.apply([
      { op: 'insertAtOffset', block, offset: 5, expectedText: 'Draft report', text: ' sales' },
      {
        op: 'setTextStyle',
        block,
        find: 'sales',
        style: {
          bold: true,
          italic: true,
          fontSizePt: 22,
          underline: true,
          fontFamily: 'Arial',
          color: '#445566',
        },
      },
      { op: 'setParagraphStyle', block, style: { align: 'center', bullet: true, level: 1 } },
    ]);
    await session.apply([
      {
        op: 'insertParagraphs',
        position: 'after',
        block,
        paragraphs: ['Detail one', 'Detail two'],
      },
    ]);
    await session.apply([{ op: 'deleteParagraph', block: shape + '/p2' }]);
    const reopened = await load(session);
    const blocks = readPptx(reopened.getModel(), { slide: 1 }).blocks;
    expect(blocks.find((b) => b.id === shape)?.preset).toBe('ellipse');
    expect(blocks.find((b) => b.id === shape)?.fill).toMatch(/AADD44/i);
    expect(blocks.find((b) => b.id === shape)?.stroke).toMatch(/BA0022/i);
    const line = blocks.find((b) => b.id === block)!;
    expect(line.text).toBe('Draft sales report');
    expect(line.style).toMatchObject({ align: 'center', level: 1, bullet: true });
    expect(line.style!.runs.find((r) => r.start === 6)).toMatchObject({
      bold: true,
      italic: true,
      fontSizePt: 22,
      underline: true,
      length: 5,
      fontFamily: 'Arial',
    });
    expect(line.style!.runs.find((r) => r.start === 6)?.color).toMatch(/445566/i);
    expect(blocks.find((b) => b.id === shape + '/p2')?.text).toBe('Detail two');
    await reopened.apply([{ op: 'deleteObject', block: shape }]);
    expect(findInPptx((await load(reopened)).getModel(), 'Draft sales report').total).toBe(0);
  });
  it('aligns and distributes in EMUs without moving the endpoints', async () => {
    const session = await openPptxSession(bytes);
    const added = await session.apply([
      box('Left', 100000, 600000),
      box('Center', 800000, 400000),
      box('Right', 3100000, 1500000),
    ]);
    const blocks = added.changes.map((c) => c.block);
    await session.apply([
      { op: 'alignObjects', blocks, align: 'top' },
      { op: 'distributeObjects', blocks, axis: 'horizontal' },
    ]);
    const model = (await load(session)).getModel();
    const bounds = blocks.map((id) => readPptx(model).blocks.find((b) => b.id === id)!.bounds!);
    expect(bounds.map((b) => b.x)).toEqual([100000, 1600000, 3100000]);
    expect(bounds.map((b) => b.y)).toEqual([400000, 400000, 400000]);
    await session.apply([
      { op: 'alignObjects', blocks: [blocks[0]!], align: 'bottom', relativeTo: 'slide' },
    ]);
    expect(readPptx(session.getModel()).blocks.find((b) => b.id === blocks[0])?.bounds?.y).toBe(
      model.size.heightEmu - 350000,
    );
  });
  it('copies speaker notes independently, creates missing notes and removes deleted parts', async () => {
    const session = await openPptxSession(bytes);
    const originalSecond = session.getModel().slides[1]!.notes?.[0]?.text;
    await session.apply([{ op: 'setSpeakerNotes', slide: 1, text: 'Original notes\nSecond line' }]);
    await session.apply([{ op: 'duplicateSlide', slide: 1 }]);
    const duplicate = session.getModel().slides[1]!.sourcePart!;
    expect(session.getModel().slides[1]?.notes?.[0]?.text).toBe('Original notes\nSecond line');
    await session.apply([{ op: 'setSpeakerNotes', slide: 2, text: 'Copied notes' }]);
    await session.apply([{ op: 'addSlide' }]);
    await session.apply([{ op: 'setSpeakerNotes', slide: 4, text: 'First speaker note' }]);
    const reopened = await load(session);
    expect(reopened.getModel().slides.map((s) => s.notes?.[0]?.text)).toMatchObject([
      'Original notes\nSecond line',
      'Copied notes',
      originalSecond,
      'First speaker note',
    ]);
    await reopened.apply([{ op: 'deleteSlide', slide: 2 }]);
    const saved = await reopened.exportBytes();
    expect(unzipSync(saved)[duplicate]).toBeUndefined();
    expect((await openPptxSession(saved)).getModel().slides).toHaveLength(3);
    await reopened.apply([{ op: 'deleteSlide', slide: 2 }]);
    await reopened.apply([{ op: 'deleteSlide', slide: 2 }]);
    await expect(reopened.apply([{ op: 'deleteSlide', slide: 1 }])).rejects.toThrow(/one slide/);
  });
  it('refuses concurrent deletes that together would leave no slides', async () => {
    const session = await openPptxSession(bytes);
    const proposal = session.createProposal();
    await proposal.apply([{ op: 'deleteSlide', slide: 1 }]);
    await session.apply([{ op: 'deleteSlide', slide: 2 }]);
    await expect(proposal.accept()).rejects.toThrow(/changed/);
    expect(session.getModel().slides).toHaveLength(1);
    expect(session.getRevision()).toBe(1);
  });
  it('preserves a newly linked slide when a pending deletion is reviewed', async () => {
    const session = await openPptxSession(bytes);
    const proposal = session.createProposal();
    await proposal.apply([{ op: 'deleteSlide', slide: 1 }]);
    await session.applyPackage('link', async (data) => {
      const parts = unzipSync(data);
      const rels = 'ppt/slides/_rels/slide2.xml.rels';
      parts[rels] = strToU8(
        strFromU8(parts[rels]!).replace(
          '</Relationships>',
          '<Relationship Id="rIdLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slide1.xml"/></Relationships>',
        ),
      );
      return {
        bytes: zipSync(parts),
        block: readPptx(session.getModel(), { slide: 2 }).blocks[0]!.id,
        label: 'Link',
        before: '',
        after: 'Linked',
      };
    });
    await expect(proposal.accept()).rejects.toThrow(/changed/);
    expect(session.getModel().slides).toHaveLength(2);
    expect(session.getRevision()).toBe(1);
  });
  it('reverts the whole turn across intervening user edits', async () => {
    const session = await openPptxSession(bytes);
    await session.apply([box('First agent change')], { group: 'two-calls' });
    await session.apply([box('Manual content')], { origin: 'user' });
    await session.apply([box('Last agent change')], { group: 'two-calls' });
    await session.revert('two-calls');
    const reopened = await load(session);
    expect(findInPptx(reopened.getModel(), 'agent change').total).toBe(0);
    expect(findInPptx(reopened.getModel(), 'Manual content').total).toBe(1);
  });

  it('returns indexed errors, skips only rejected edits and still groups undo', async () => {
    const session = await openPptxSession(bytes);
    const kit = createPptxAgent(session);
    const ops = [
      box('Accepted A'),
      { op: 'replaceText', block: 'missing', find: 'a', replace: 'b' },
      box('Accepted B'),
    ];
    const failed = await kit.callTool('pptx_edit', { revision: 0, ops, onRefusal: 'abort' });
    expect(failed.isError).toBe(true);
    expect(failed.structuredContent?.refused).toMatchObject([{ index: 1, code: 'invalid_target' }]);
    expect(session.getRevision()).toBe(0);
    const good = await kit.callTool('pptx_edit', { revision: 0, ops, onRefusal: 'skip' });
    expect(good.structuredContent).toMatchObject({
      changes: 2,
      results: [{ index: 0 }, { index: 2 }],
      refused: [{ index: 1 }],
    });
    expect(session.getRevision()).toBe(1);
    expect(await session.undo()).toBe(true);
    expect(session.canUndo()).toBe(false);
  });
  it('rebases and selectively reverts across manual changes to other paragraphs', async () => {
    const session = await openPptxSession(bytes);
    const shape = (await session.apply([box('Heading\nBody')])).changes[0]!.block;
    const title = shape + '/p1',
      body = shape + '/p2';
    const edit = (block: string, text: string) => ({ op: 'setText' as const, block, text });
    const proposal = session.createProposal('turn');
    await proposal.apply([edit(title, 'Reviewed')]);
    await session.apply([edit(body, 'First manual change')], { origin: 'user' });
    await proposal.rebase();
    expect(findInPptx(proposal.getModel(), 'First manual change').total).toBe(1);
    await session.apply([edit(body, 'Next manual change')], { origin: 'user' });
    const events: string[] = [];
    session.subscribe((event) => {
      events.push(event.origin);
      expect(event.touched.length).toBeGreaterThan(0);
    });
    await proposal.accept();
    expect(findInPptx(session.getModel(), 'Next manual change').total).toBe(1);
    await session.apply([edit(body, 'Last manual change')], { origin: 'user' });
    expect(await session.revert('turn')).toBe(true);
    expect(findInPptx(session.getModel(), 'Reviewed').total).toBe(0);
    expect(findInPptx(session.getModel(), 'Last manual change').total).toBe(1);
    expect(session.canRevert('turn')).toBe(false);
    expect(await session.undo()).toBe(true);
    expect(session.canRevert('turn')).toBe(true);
    expect(findInPptx(session.getModel(), 'Reviewed').total).toBe(1);
    expect(events).toEqual(['user', 'user', 'revert', 'undo']);
    await session.apply([edit(title, 'Manual title')]);
    await expect(session.revert('turn')).rejects.toThrow(/changed/);
    expect(findInPptx(session.getModel(), 'Manual title').total).toBe(1);
  });
});

describe('agent integration', () => {
  it('stages a host editor once, accepts it independently and shares undo', async () => {
    const session = await openPptxSession(bytes);
    const paragraph = readPptx(session.getModel(), { slide: 1 }).blocks.find(
      (b) => b.kind === 'paragraph' && b.editable,
    )!;
    let invocations = 0;
    const editor = {
      name: 'edit_title',
      description: 'Update a title',
      inputSchema: {
        type: 'object',
        properties: { title: { type: 'string' } },
        required: ['title'],
      },
      async edit(input: Record<string, unknown>, data: Uint8Array) {
        invocations++;
        const copy = await openPptxSession(data);
        const after = String(input.title);
        await copy.apply([{ op: 'setText', block: paragraph.id, text: after }]);
        return {
          bytes: await copy.exportBytes(),
          block: paragraph.id,
          label: 'Title',
          before: paragraph.text,
          after,
        };
      },
    };
    const kit = createPptxAgent(session, {
      edits: 'propose',
      editTools: [editor],
      turnId: 'extend',
    });
    expect(kit.listTools().tools.at(-1)?.name).toBe('edit_title');
    expect((await kit.callTool('edit_title', { title: 'Missing revision' })).isError).toBe(true);
    expect(
      (
        await kit.callTool('pptx_edit', {
          revision: 0,
          ops: [{ op: 'setSpeakerNotes', slide: 2, text: 'Omitted note' }],
        })
      ).isError,
    ).toBeFalsy();
    const result = await kit.callTool('edit_title', { revision: 1, title: 'Extended title' });
    expect(result.structuredContent?.proposed).toBe(true);
    expect(session.getRevision()).toBe(0);
    await kit.getProposal()!.accept({ only: [1] });
    expect(invocations).toBe(1);
    expect(findInPptx(session.getModel(), 'Extended title').total).toBeGreaterThan(0);
    expect(findInPptx(session.getModel(), 'Omitted note').total).toBe(0);
    expect(await session.undo('extend')).toBe(true);
    expect(Buffer.compare(await session.exportBytes(), bytes)).toBe(0);
    const locked = createPptxAgent(session, { readOnly: true, editTools: [editor] });
    expect(locked.tools.map((t) => t.name)).not.toContain('edit_title');
    await expect(
      session.applyPackage('bad', async () => ({
        bytes: new Uint8Array([1, 2]),
        label: 'Invalid',
        block: paragraph.id,
        before: '',
        after: '',
      })),
    ).rejects.toThrow();
    expect(Buffer.compare(await session.exportBytes(), bytes)).toBe(0);
  });
  it('paces whole inputs by word, honors reduced motion and aborts without committing', async () => {
    const session = await openPptxSession(bytes);
    const options = {
      op: 'addShape',
      preset: 'rect',
      slide: 1,
      bounds: { x: 100000, y: 200000, width: 4000000, height: 450000 },
      text: 'A longer heading for the slide',
    };
    const input = { revision: 0, ops: [options] };
    for (const animateWords of [true, false]) {
      const controller = new AbortController();
      const kit = createPptxAgent(session, {
        streaming: true,
        animateWords,
        signal: controller.signal,
      });
      const stream = kit.stream!;
      stream.handle({ type: 'tool-start', name: 'pptx_edit', id: 'word' });
      stream.handle({ type: 'tool-input', input, id: 'word' });
      const text = stream.getWriting()[0]!.changes[0]!.after;
      expect(text.trim()).toBe(animateWords ? 'A' : options.text);
      if (animateWords) {
        const execution = kit.callTool('pptx_edit', input, 'word');
        await Promise.resolve();
        controller.abort();
        expect((await execution).isError).toBe(true);
        expect(session.getRevision()).toBe(0);
      }
      stream.settle();
    }
    const kit = createPptxAgent(session, { streaming: true });
    const frames = new Set<string>();
    kit.stream!.subscribe(() => {
      const text = kit.stream!.getWriting()[0]?.changes[0]?.after;
      if (text) frames.add(text);
    });
    kit.stream!.handle({ type: 'tool-start', name: 'pptx_edit', id: 'word' });
    kit.stream!.handle({ type: 'tool-input', input, id: 'word' });
    expect((await kit.callTool('pptx_edit', input, 'word')).isError).toBeFalsy();
    expect(frames.size).toBeGreaterThan(2);
    expect(frames.has(options.text)).toBe(true);
    kit.stream!.settle();
  });
});
