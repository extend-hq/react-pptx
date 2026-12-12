// @vitest-environment node
import { readFileSync } from 'node:fs';
import { describe, it, expect } from 'vitest';
import { strFromU8, unzipSync } from 'fflate/browser';
import {
  createPptxAgent,
  createPptxTools,
  openPptxSession,
  setWasmSource,
  readPptx,
  runPptxEdit,
  type PptxOpName,
} from './index';
const bytes = new Uint8Array(
  readFileSync(new URL('../../../../tests/fixtures/generated/viewer-smoke.pptx', import.meta.url)),
);
setWasmSource(
  new Uint8Array(readFileSync(new URL('../../../wasm/pkg/pptx_wasm_bg.wasm', import.meta.url))),
);
const bounds = { x: 500000, y: 600000, width: 3000000, height: 900000 };
async function start() {
  const session = await openPptxSession(bytes);
  const added = await session.apply([{ op: 'addTextBox', text: 'First Second', slide: 1, bounds }]);
  const id = added.changes[0]!.block;
  return { session, id, block: id + '/p1', next: id + '/p2' };
}
describe('edit tool contract', () => {
  it('enforces the selected operations in the schema, instructions, preview and execution', async () => {
    const { session, block } = await start();
    const operations: PptxOpName[] = ['formatText'];
    const agent = createPptxAgent(session, { operations, streaming: true });
    operations.push('setText');
    const tool = agent.listTools().tools.find((t) => t.name === 'pptx_edit')!;
    expect(tool.inputSchema.required).toEqual(['ops']);
    const fields = tool.inputSchema.properties!.ops!.items!.properties!;
    expect(Object.keys(fields).sort()).toEqual(['block', 'find', 'occurrence', 'op', 'style']);
    expect(fields.op?.enum).toEqual(['formatText']);
    expect(fields.style?.properties).not.toHaveProperty('bullet');
    expect(tool.description).not.toContain('replaceText');
    expect(agent.instructions).not.toContain('replaceText');
    const input = { ops: [{ op: 'setText', block, text: 'Must not appear' }] };
    agent.stream!.handle({ id: 'bad', type: 'tool-start', name: 'pptx_edit' });
    agent.stream!.handle({ id: 'bad', type: 'tool-input', input });
    agent.stream!.flush();
    expect(agent.stream!.getPreview()).toBeUndefined();
    expect((await agent.callTool('pptx_edit', input)).isError).toBe(true);
    expect(
      (
        await agent.callTool('pptx_edit', {
          ops: [{ op: 'setTextStyle', block, style: { bold: true } }],
        })
      ).isError,
    ).toBe(true);
    expect(session.getRevision()).toBe(1);
    agent.stream!.settle();
    const readOnly = createPptxAgent(session, { operations: [], streaming: true });
    expect(readOnly.listTools().tools.map((t) => t.name)).toEqual(['pptx_read', 'pptx_find']);
    expect(readOnly.stream).toBeUndefined();
  });
  it('reads, proposes and removes mixed run highlights without changing text or adjacent formatting', async () => {
    const { session, block } = await start();
    const agent = createPptxAgent(session);
    const xml = async () =>
      strFromU8(unzipSync(await session.exportBytes())['ppt/slides/slide1.xml']!);
    const runs = async () => {
      const copy = await openPptxSession(await session.exportBytes());
      return readPptx(copy.getModel()).blocks.find((b) => b.id === block)!.style!.runs;
    };
    const marked = await agent.callTool('pptx_edit', {
      ops: [
        { op: 'formatText', block, find: 'First', style: { highlight: '#ffee00', bold: true } },
        { op: 'formatText', block, find: 'Second', style: { highlight: '22FF88', italic: true } },
      ],
    });
    expect(marked.isError).toBeFalsy();
    expect(await xml()).toContain('<a:highlight><a:srgbClr val="FFEE00"/></a:highlight>');
    const styles = await runs();
    expect(styles).toMatchObject([
      { start: 0, length: 5, bold: true, highlight: expect.stringMatching(/ffee00/i) },
      { start: 5, length: 1 },
      { start: 6, length: 6, italic: true, highlight: expect.stringMatching(/22ff88/i) },
    ]);
    const read = await agent.callTool('pptx_read', { slide: 1, formatting: true });
    expect(read.structuredContent).toMatchObject({
      blocks: expect.arrayContaining([
        expect.objectContaining({ id: block, style: expect.objectContaining({ runs: styles }) }),
      ]),
    });
    const compact = await agent.callTool('pptx_read', { slide: 1, formatting: false });
    expect(JSON.stringify(compact.structuredContent)).not.toContain('"runs"');
    const reviewing = createPptxAgent(session, { edits: 'propose' });
    const clear = { op: 'formatText', block, style: { highlight: 'none' } };
    expect((await reviewing.callTool('pptx_edit', { ops: [clear] })).isError).toBeFalsy();
    expect(await runs()).toEqual(styles);
    expect((await reviewing.getProposal()!.accept()).ok).toBe(true);
    expect(await xml()).not.toContain('<a:highlight>');
    expect(await runs()).toEqual(styles.map(({ highlight, ...rest }) => rest));
    expect(await session.undo()).toBe(true);
    expect(await runs()).toEqual(styles);
    expect(await session.redo()).toBe(true);
    expect(await xml()).not.toContain('<a:highlight>');
  });
  it('supports ops alone, null optionals, mixed refusals and compact model reports', async () => {
    const { session, block } = await start();
    const agent = createPptxAgent(session);
    const result = await agent.callTool('pptx_edit', {
      revision: null,
      ops: [
        { op: 'replaceText', block, find: 'First', replace: 'Updated', occurrence: null },
        { op: 'formatText', block, find: 'Second', style: { bold: true, fontFamily: null } },
        { op: 'replaceText', block, find: 'Missing', replace: 'Ignored' },
      ],
    });
    expect(result.isError).toBeFalsy();
    expect(result.structuredContent).toMatchObject({
      applied: true,
      changes: 2,
      touched: [{ block, change: 'changed' }],
      refused: [{ index: 2, block }],
      results: [
        { op: 'replaceText', changed: [block] },
        { op: 'formatText', changed: [block] },
      ],
    });
    expect(result.content[0]?.text).toContain('Updated Second');
    expect(result.content[0]?.text).toContain('Edit 3 was refused');
    await session.apply([{ op: 'setText', block, text: 'Manual' }]);
    const input = { ops: [{ op: 'setText', block, text: 'After read' }] };
    expect((await agent.callTool('pptx_edit', input)).isError).toBe(true);
    await agent.callTool('pptx_read', { slide: 1, from: null });
    expect((await agent.callTool('pptx_edit', input)).isError).toBeFalsy();
  });
  it('names missing replacement fields and distinguishes a pending draft from a saved edit', async () => {
    const { session, block } = await start();
    const agent = createPptxAgent(session, { edits: 'propose' });
    const replace = (args: Record<string, string>) =>
      agent.callTool('pptx_edit', { ops: [{ op: 'replaceText', block, ...args }] });
    for (const key of ['find', 'replace']) {
      const refused = await replace(key === 'find' ? { replace: 'New' } : { find: 'First' });
      expect(refused.isError).toBe(true);
      expect(refused.content[0]?.text).toContain('requires "' + key + '"');
      expect(refused.structuredContent).toMatchObject({ applied: false, proposed: false });
      expect(agent.getProposal()).toBeUndefined();
    }
    const result = await replace({ find: 'First', replace: 'New' });
    expect(result.structuredContent).toMatchObject({ applied: false, proposed: true });
    expect(result.content[0]?.text).toContain('Pending user review');
    expect(session.getRevision()).toBe(1);
    expect(agent.getProposal()?.getEdits()).toHaveLength(1);
  });
  it('splits and joins rich paragraphs, inserts aligned text, deletes a block and reviews the result', async () => {
    const { session, block, next } = await start();
    const agent = createPptxAgent(session, { edits: 'propose' });
    const edit = async (op: Record<string, unknown>) => {
      const result = await agent.callTool('pptx_edit', { ops: [op] });
      expect(result.isError, result.content[0]?.text).toBeFalsy();
      return result.structuredContent!;
    };
    await edit({ op: 'formatText', block, find: 'Second', style: { italic: true } });
    expect((await edit({ op: 'splitParagraph', block, find: 'Second' })).results).toMatchObject([
      { changed: [block], created: [next] },
    ]);
    await edit({ op: 'joinParagraphs', block, next, text: 'and ' });
    await edit({
      op: 'insertParagraphs',
      after: block,
      paragraphs: [{ text: 'Extra', align: 'right' }, { text: 'Remove' }],
    });
    await edit({ op: 'deleteBlock', block: next.slice(0, -1) + '3' });
    await edit({ op: 'setParagraphStyle', block, align: 'center' });
    const proposal = agent.getProposal()!;
    expect(proposal.getEdits()).toHaveLength(6);
    expect(proposal.ops[0]?.op).toBe('formatText');
    expect(proposal.status).toBe('open');
    expect(proposal.preview).toBe(proposal.getModel());
    expect(proposal.touched).toContain(block);
    expect(await proposal.accept()).toMatchObject({ ok: true, revision: 2 });
    expect(proposal.status).toBe('accepted');
    const blocks = readPptx(session.getModel()).blocks;
    const edited = blocks.find((b) => b.id === block)!;
    expect(edited.text).toBe('First and Second');
    expect(edited.style?.align).toBe('center');
    expect(edited.style?.runs.at(-1)?.italic).toBe(true);
    expect(blocks.find((b) => b.id === next)?.style?.align).toBe('right');
  });
  it('continues compatible proposals across turns with independent tool ids and signals', async () => {
    const { session, block } = await start();
    const options = { edits: 'propose', operations: ['replaceText', 'formatText'] } as const;
    const controller = new AbortController();
    const first = createPptxAgent(session, { ...options, signal: controller.signal });
    const replace = (find: string, replace: string) => ({
      ops: [{ op: 'replaceText', block, find, replace }],
    });
    await first.callTool('pptx_edit', replace('First', 'Updated'), 'call');
    const review = first.getProposal()!;
    controller.abort();
    expect(
      createPptxAgent(session, { ...options, operations: ['replaceText'] }).getProposal(),
    ).toBeUndefined();
    expect(
      createPptxAgent(session, { ...options, commentAuthor: 'Another' }).getProposal(),
    ).toBeUndefined();
    expect(createPptxAgent(session, { ...options, readOnly: true }).getProposal()).toBeUndefined();
    expect(createPptxAgent(session).getProposal()).toBeUndefined();
    expect(createPptxTools(session, options).getProposal()).toBeUndefined();
    const updates: unknown[] = [];
    const next = createPptxAgent(session, {
      ...options,
      operations: ['formatText', 'replaceText'],
      onProposal: (p) => updates.push(p),
    });
    expect(next.getProposal()).toBe(review);
    const [read, find] = await Promise.all([
      next.callTool('pptx_read', { slide: 1 }),
      next.callTool('pptx_find', { query: 'Updated' }),
    ]);
    expect(JSON.stringify(read.structuredContent)).toContain('Updated Second');
    expect(JSON.stringify(find.structuredContent)).toContain(block);
    expect(updates).toHaveLength(0);
    expect(
      (await next.callTool('pptx_edit', replace('Updated', 'Final'), 'call')).isError,
    ).toBeFalsy();
    expect(updates).toEqual([review]);
    expect(review.getEdits()).toHaveLength(2);
    const text = () => readPptx(session.getModel()).blocks.find((b) => b.id === block)?.text;
    expect(text()).toBe('First Second');
    await review.accept();
    expect(createPptxAgent(session, options).getProposal()).toBeUndefined();
    expect(text()).toBe('Final Second');
    await session.undo();
    expect(text()).toBe('First Second');
  });

  it('includes independent live changes and refuses conflicting follow-ups without replacing the draft', async () => {
    const { session, block } = await start();
    const turn = () => createPptxAgent(session, { edits: 'propose' });
    const agent = turn();
    const edit = { ops: [{ op: 'replaceText', block, find: 'First', replace: 'Draft' }] };
    await agent.callTool('pptx_edit', edit);
    const review = agent.getProposal()!;
    await session.apply([{ op: 'addTextBox', slide: 2, text: 'Live edit', bounds }]);
    const followUp = turn();
    const read = await followUp.callTool('pptx_read', {});
    expect(JSON.stringify(read.structuredContent)).toContain('Live edit');
    expect(JSON.stringify(read.structuredContent)).toContain('Draft Second');
    await session.apply([{ op: 'setText', block, text: 'User text' }]);
    const conflict = await followUp.callTool('pptx_read', {});
    expect(conflict.isError).toBe(true);
    expect(JSON.stringify(conflict.content)).toContain('Resolve any conflicting pending edits');
    expect((await turn().callTool('pptx_find', { query: 'Draft' })).isError).toBe(true);
    expect((await turn().callTool('pptx_edit', edit)).isError).toBe(true);
    await expect(review.accept()).rejects.toThrow();
    expect(turn().getProposal()).toBe(review);
    expect(review.getEdits()).toHaveLength(1);
    expect(readPptx(review.preview).blocks.find((b) => b.id === block)?.text).toBe('Draft Second');
    review.discard();
    expect(turn().getProposal()).toBeUndefined();
    expect(readPptx(session.getModel()).blocks.find((b) => b.id === block)?.text).toBe('User text');
  });

  it('uses host identity for comments and reopens them', async () => {
    const { session, block } = await start();
    const agent = createPptxAgent(session, { operations: ['addComment'], commentAuthor: 'Review' });
    const result = await agent.callTool('pptx_edit', {
      ops: [{ op: 'addComment', block, find: 'First', text: 'Check spelling', author: 'Override' }],
    });
    expect(result.isError, result.content[0]?.text).toBeFalsy();
    const saved = await openPptxSession(await session.exportBytes());
    expect(saved.getModel().slides[0]!.comments?.[0]).toMatchObject({
      author: 'Review',
      text: 'Check spelling',
    });
  });
  it('uses one-based table actions and makes isolated edits without changing the source', async () => {
    const source = bytes.slice();
    const first = await runPptxEdit(source, {
      ops: [{ op: 'insertTable', slide: 1, bounds, rows: [['Old']] }],
    });
    const block = readPptx(first.model, { slide: 1 }).blocks.find((b) => b.kind === 'table')!.id;
    const second = await runPptxEdit(first.bytes, {
      ops: [{ op: 'editTable', block, action: 'insertRow', index: 1, values: ['New'] }],
    });
    expect(second.result.isError).toBeFalsy();
    expect(readPptx(second.model).blocks.find((b) => b.id === block + '/r1c1/p1')?.text).toBe(
      'New',
    );
    expect(readPptx(first.model).blocks.find((b) => b.id === block + '/r1c1/p1')?.text).toBe('Old');
    expect(Buffer.compare(bytes, source)).toBe(0);
  });
  it('applies ordered structural edits as one revision and pins earlier proposals across slide insertions', async () => {
    const { session, block, next } = await start();
    const proposal = session.createProposal();
    await proposal.apply([
      { op: 'insertParagraphs', before: block, paragraphs: [{ text: 'Leading' }] },
      { op: 'formatText', block: next, style: { bold: true } },
      { op: 'addSlide' },
      { op: 'setSpeakerNotes', slide: 3, text: 'New notes' },
    ]);
    await expect(proposal.accept({ only: [1, 2, 3] })).rejects.toThrow(/depends/);
    await expect(proposal.accept({ only: [3] })).rejects.toThrow(/depends/);
    await proposal.accept({ only: [2, 3] });
    expect(session.getRevision()).toBe(2);
    expect(session.getModel().slides.at(-1)?.notes?.[0]?.text).toBe('New notes');
    expect(await session.undo()).toBe(true);
    expect(session.getModel().slides).toHaveLength(2);
  });
  it('streams ordered paragraph inputs without a revision and discards stale previews', async () => {
    const { session, block } = await start();
    const agent = createPptxAgent(session, { streaming: true, operations: ['insertParagraphs'] });
    const stream = agent.stream!;
    const input = {
      ops: [{ op: 'insertParagraphs', after: block, paragraphs: [{ text: 'Streamed paragraph' }] }],
    };
    stream.handle({ type: 'tool-start', id: 'insert', name: 'pptx_edit' });
    stream.handle({ type: 'tool-input', id: 'insert', input });
    stream.flush();
    expect(readPptx(stream.getPreview()!).blocks.some((b) => b.text === 'Streamed paragraph')).toBe(
      true,
    );
    await session.apply([{ op: 'setText', block, text: 'Replaced manually' }]);
    stream.flush();
    expect(stream.getPreview()).toBeUndefined();
    expect((await agent.callTool('pptx_edit', input)).isError).toBe(true);
    stream.settle();
  });
});
