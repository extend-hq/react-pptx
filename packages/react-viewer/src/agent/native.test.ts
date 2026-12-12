// @vitest-environment node
import { readFileSync } from 'node:fs';
import { describe, it, expect } from 'vitest';
import { strFromU8, unzipSync } from 'fflate/browser';
import { createPptxAgent, openPptxSession, setWasmSource, readPptx, type PptxOp } from './index';
import { indexPptxBlocks } from './read';
import { parseXml, relPart, related, targetOf } from './slide-order';

const bytes = new Uint8Array(
  readFileSync(new URL('../../../../tests/fixtures/generated/viewer-smoke.pptx', import.meta.url)),
);
setWasmSource(
  new Uint8Array(readFileSync(new URL('../../../wasm/pkg/pptx_wasm_bg.wasm', import.meta.url))),
);
const bounds = { x: 500000, y: 800000, width: 4500000, height: 2400000 };
const data =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=';
type Session = Awaited<ReturnType<typeof openPptxSession>>;
const blocks = (s: Session, slide = 1) => readPptx(s.getModel(), { slide }).blocks;
const apply = async (s: Session, ...ops: PptxOp[]) => (await s.apply(ops)).changes[0]!.block;
const reopen = async (s: Session) => openPptxSession(await s.exportBytes());
const xml = async (s: Session, part = 'ppt/slides/slide1.xml') =>
  strFromU8(unzipSync(await s.exportBytes())[part]!);
const chartData = {
  categories: ['A & B', '<Q2>'],
  series: [{ name: 'Growth', values: [1.5, -2] }],
};
describe('native presentation editing', () => {
  it('creates, crops and privately replaces embedded pictures', async () => {
    const s = await openPptxSession(bytes);
    const id = await apply(s, { op: 'addImage', slide: 1, bounds, data, altText: 'Logo' });
    const copy = await apply(s, { op: 'addImage', slide: 1, bounds, sourceBlock: id });
    await apply(s, { op: 'replaceImage', block: id, data, altText: 'Updated' });
    await apply(s, { op: 'cropImage', block: copy, crop: { left: 0.2, bottom: 0.1 } });
    const saved = await reopen(s);
    const a = indexPptxBlocks(saved.getModel()).get(id)!.node!;
    const b = indexPptxBlocks(saved.getModel()).get(copy)!.node!;
    expect(a.type).toBe('image');
    expect(a.altText ?? a.description).toBe('Updated');
    expect(b.type === 'image' && b.crop?.left).toBeCloseTo(0.2);
    const rels = await xml(s, 'ppt/slides/_rels/slide1.xml.rels');
    expect(rels).toContain('image1.png');
    expect(rels).toContain('image2.png');
    await expect(apply(s, { op: 'cropImage', block: copy, crop: { left: 1 } })).rejects.toThrow();
  });
  it('creates and resizes a table and preserves formatted merged content', async () => {
    const s = await openPptxSession(bytes);
    const block = await apply(s, {
      op: 'addTable',
      slide: 1,
      bounds,
      rows: [
        ['A', 'B'],
        ['C', 'D'],
      ],
    });
    await apply(s, { op: 'insertTableRow', block, row: 2, values: ['M', 'N'] });
    await apply(s, { op: 'insertTableColumn', block, column: 3, values: ['X', 'Y', 'Z'] });
    expect(blocks(s).find((b) => b.id === block + '/r2c3/p1')?.text).toBe('Y');
    await apply(s, { op: 'deleteTableRow', block, row: 2 });
    await apply(s, { op: 'deleteTableColumn', block, column: 3 });
    await apply(s, {
      op: 'setCellStyle',
      block,
      row: 1,
      column: 1,
      fill: '444444',
      stroke: '000000',
      vertical: 'middle',
      style: { bold: true, color: 'ffffff' },
    });
    await apply(s, { op: 'mergeTableCells', block, row: 1, column: 1, endRow: 2, endColumn: 2 });
    const cells = blocks(await reopen(s)).filter((b) => b.id.startsWith(block + '/'));
    expect(cells.map((b) => b.text)).toEqual(['A', 'B', 'C', 'D']);
    expect(cells[0]?.style?.runs[0]?.bold).toBe(true);
    await expect(apply(s, { op: 'deleteTableRow', block, row: 2 })).rejects.toThrow(/merged/);
    await apply(s, { op: 'splitTableCell', block, row: 1, column: 1 });
    expect(blocks(s).some((b) => b.id === block + '/r2c2/p1')).toBe(true);
  });
  it('writes category charts and an editable workbook with matching values', async () => {
    const s = await openPptxSession(bytes);
    const result = await s.apply(
      (['column', 'bar', 'line', 'pie', 'area', 'doughnut'] as const).map((chartType) => ({
        op: 'addChart',
        slide: 1,
        bounds,
        chartType,
        title: 'Details',
        ...chartData,
      })),
    );
    const opened = await reopen(s);
    expect(result.changes).toHaveLength(6);
    for (const change of result.changes) {
      const block = blocks(opened).find((b) => b.id === change.block)!;
      expect(block.chart?.series[0]).toMatchObject({
        name: 'Growth',
        values: [1.5, -2],
        categories: chartData.categories,
      });
      expect(block.chart?.title).toBe('Details');
    }
    const parts = unzipSync(await s.exportBytes());
    const book = unzipSync(parts['ppt/embeddings/data1.xlsx']!);
    const sheet = strFromU8(book['xl/worksheets/sheet1.xml']!);
    expect(sheet).toContain('A &amp; B');
    expect(sheet).toContain('<v>-2</v>');
  });
  it('isolates a duplicate chart and its workbook when replacing series', async () => {
    const s = await openPptxSession(bytes);
    await apply(s, { op: 'duplicateSlide', slide: 2 });
    const block = blocks(s, 3).find((b) => b.kind === 'chart')!.id;
    const old = unzipSync(await s.exportBytes());
    await apply(s, { op: 'setChartData', block, ...chartData });
    const parts = unzipSync(await s.exportBytes());
    const saved = await reopen(s);
    expect(blocks(saved, 3).find((b) => b.kind === 'chart')!.chart?.series[0]?.values).toEqual([
      1.5, -2,
    ]);
    expect(blocks(saved, 2).find((b) => b.kind === 'chart')!.chart?.series[0]?.values).toEqual([
      700, 280, 70,
    ]);
    for (const name of ['ppt/charts/chart1.xml', 'ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx'])
      expect(Buffer.compare(parts[name]!, old[name]!)).toBe(0);
    const path = 'ppt/charts/chart2.xml';
    const book = targetOf(path, related(parseXml(strFromU8(parts[relPart(path)]!)), 'package'));
    const updated = unzipSync(parts[book]!);
    expect(strFromU8(updated['xl/worksheets/chartData1.xml']!)).toContain('Growth');
    expect(strFromU8(parts[path]!)).toContain('ChartData1!$B$2:$B$3');
    expect(
      Buffer.compare(
        updated['xl/worksheets/sheet1.xml']!,
        unzipSync(old['ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx']!)[
          'xl/worksheets/sheet1.xml'
        ]!,
      ),
    ).toBe(0);
  });
  it('writes animation sequences, transitions and clears both', async () => {
    const s = await openPptxSession(bytes);
    const block = blocks(s).find((b) => b.kind === 'shape')!.id;
    await apply(
      s,
      {
        op: 'setTransition',
        slide: 1,
        effect: 'wipe',
        direction: 'left',
        durationMs: 670,
        advanceAfterMs: 4000,
      },
      {
        op: 'setAnimations',
        slide: 1,
        animations: [
          { block, effect: 'fadeIn' },
          { block, effect: 'wipeOut', trigger: 'afterPrevious', durationMs: 600, delayMs: 50 },
        ],
      },
    );
    const slide = (await reopen(s)).getModel().slides[0]!;
    expect(slide.transition?.effect?.kind).toBe('wipe');
    expect(slide.transition?.durationMs).toBe(670);
    expect(slide.timing?.nodes?.length).toBeGreaterThan(0);
    expect(slide.timing?.sourceXml).toContain('afterEffect');
    await expect(apply(s, { op: 'deleteObject', block })).rejects.toThrow(/referenced/);
    await apply(
      s,
      { op: 'setAnimations', slide: 1, animations: [] },
      { op: 'setTransition', slide: 1, effect: 'none' },
    );
    expect(s.getModel().slides[0]?.timing).toBeUndefined();
    expect(s.getModel().slides[0]?.transition).toBeUndefined();
  });
  it('groups, moves and ungroups without losing child targets and connects them', async () => {
    const s = await openPptxSession(bytes);
    const ids = (
      await s.apply(
        [0, 5000000].map((x) => ({
          op: 'addShape',
          slide: 1,
          preset: 'rect',
          bounds: { ...bounds, x },
        })),
      )
    ).changes.map((c) => c.block);
    const group = await apply(s, { op: 'groupObjects', blocks: ids });
    const grouped = blocks(s).find((b) => b.id === group)!;
    expect(grouped.children).toEqual(ids);
    await apply(s, { op: 'setBounds', block: group, bounds: { ...grouped.bounds!, x: 100000 } });
    await apply(s, { op: 'ungroupObjects', block: group });
    expect(blocks(s).find((b) => b.id === ids[1])?.bounds?.x).toBe(5100000);
    const line = await apply(s, { op: 'addConnector', blocks: ids, arrow: true });
    await apply(s, {
      op: 'setConnector',
      block: line,
      connector: 'elbow',
      blocks: [...ids].reverse(),
      stroke: 'CC2244',
    });
    expect(blocks(await reopen(s)).find((b) => b.id === line)?.connector).toMatchObject({
      start: ids[1],
      end: ids[0],
    });
    await expect(apply(s, { op: 'deleteObject', block: ids[0]! })).rejects.toThrow(/referenced/);
  });
  it('applies shared designs and targets a new placeholder', async () => {
    const s = await openPptxSession(bytes);
    await apply(
      s,
      { op: 'setTheme', slide: 1, colors: { accent1: '3388AB' }, majorFont: 'Georgia' },
      { op: 'setLayout', slide: 1, name: 'Updated layout', background: 'ddeeff' },
      { op: 'setMaster', slide: 1, name: 'Updated master', background: 'ffffff' },
    );
    const layoutId = s.getModel().layouts[0]!.id;
    await apply(s, { op: 'setSlideLayout', slide: 2, layoutId });
    await apply(s, {
      op: 'addPlaceholder',
      slide: 1,
      scope: 'layout',
      bounds,
      placeholderType: 'body',
      text: 'Draft',
    });
    await apply(s, {
      op: 'setPlaceholder',
      slide: 1,
      scope: 'layout',
      placeholder: readPptx(s.getModel(), { slide: 1 }).design!.layoutPlaceholders[0]!.placeholder,
      text: 'Shared text',
      style: { bold: true },
      fill: '336699',
    });
    const saved = await reopen(s);
    const design = readPptx(saved.getModel(), { slide: 2 }).design!;
    expect(design.layouts[0]?.name).toBe('Updated layout');
    expect(design.theme?.majorFont).toBe('Georgia');
    expect(design.layoutPlaceholders[0]?.placeholder).toBe(2);
    expect(await xml(saved, layoutId)).toContain('Shared text');
    expect(await xml(saved, saved.getModel().masters[0]!.id)).toContain('Updated master');
  });
  it('assigns quoted hyperlinks, protects internal targets and unlinks cleanly', async () => {
    const s = await openPptxSession(bytes);
    const id = await apply(s, { op: 'addTextBox', slide: 1, bounds, text: 'See details' });
    await apply(
      s,
      {
        op: 'setHyperlink',
        block: id + '/p1',
        find: 'details',
        url: 'https://example.org/details',
      },
      { op: 'setHyperlink', block: id, targetSlide: 2 },
    );
    expect(await xml(s)).toContain('ppaction://hlinksldjump');
    expect(
      blocks(s)
        .find((b) => b.id === id + '/p1')
        ?.style?.runs.at(-1)?.hyperlink,
    ).toBe('https://example.org/details');
    await expect(apply(s, { op: 'deleteSlide', slide: 2 })).rejects.toThrow(/links/);
    await apply(s, { op: 'setHyperlink', block: id, remove: true });
    await apply(s, { op: 'deleteSlide', slide: 2 });
    expect((await reopen(s)).getModel().slides).toHaveLength(1);
  });
  it('reviews a subset through the harness and restores original bytes on undo', async () => {
    const s = await openPptxSession(bytes);
    const kit = createPptxAgent(s, { edits: 'propose' });
    const result = await kit.callTool('pptx_edit', {
      revision: 0,
      ops: [
        { op: 'addImage', slide: 1, data, bounds },
        { op: 'addTable', slide: 1, bounds, rows: [['A']] },
        { op: 'setTransition', slide: 1, effect: 'fade' },
      ],
    });
    expect(result.isError).toBeFalsy();
    const proposal = kit.getProposal()!;
    const block = proposal.getEdits()[1]!.block;
    await proposal.apply([{ op: 'setCellStyle', block, row: 1, column: 1, fill: 'FFAA11' }]);
    await proposal.accept({ only: [1, 2, 3] });
    expect(blocks(s).some((b) => b.kind === 'image')).toBe(false);
    expect(await xml(s)).toContain('FFAA11');
    expect(await s.undo()).toBe(true);
    expect(Buffer.compare(await s.exportBytes(), bytes)).toBe(0);
  });

  it('removes pictures, charts and tables with their unused slide links', async () => {
    const s = await openPptxSession(bytes);
    const added = await s.apply([
      { op: 'addTable', slide: 1, bounds, rows: [['Heading']] },
      { op: 'addChart', slide: 1, bounds, chartType: 'line', ...chartData },
      { op: 'addImage', slide: 1, data, bounds },
    ]);
    await s.apply(added.changes.map(({ block }) => ({ op: 'deleteObject', block })));
    const saved = await reopen(s);
    expect(blocks(saved).filter((b) => ['table', 'chart', 'image'].includes(b.kind))).toEqual([]);
    expect(await xml(saved, 'ppt/slides/_rels/slide1.xml.rels')).not.toMatch(
      /relationships\/(image|chart)"/,
    );
  });
  it('rejects partial replay with shifted table coordinates', async () => {
    const s = await openPptxSession(bytes);
    const block = await apply(s, {
      op: 'addTable',
      slide: 1,
      bounds,
      rows: [['First'], ['Second']],
    });
    const proposal = s.createProposal();
    await proposal.apply([{ op: 'insertTableRow', block, row: 1, values: ['Before'] }]);
    await proposal.apply([{ op: 'setText', block: block + '/r2c1/p1', text: 'New first' }]);
    await expect(proposal.accept({ only: [1] })).rejects.toThrow(/depends/);
    expect(blocks(s).find((b) => b.id === block + '/r2c1/p1')?.text).toBe('Second');
    expect(s.getRevision()).toBe(1);
  });
  it('guards pending removal of a new connector endpoint', async () => {
    const s = await openPptxSession(bytes);
    const ids = blocks(s)
      .filter((b) => b.kind === 'shape')
      .slice(0, 2)
      .map((b) => b.id);
    const proposal = s.createProposal();
    await proposal.apply([{ op: 'deleteObject', block: ids[0]! }]);
    const connector = await apply(s, { op: 'addConnector', blocks: ids });
    await expect(proposal.accept()).rejects.toThrow(/changed/);
    expect(blocks(s).find((b) => b.id === connector)?.connector?.start).toBe(ids[0]);
  });
  it('aborts invalid media and skips invalid operations without leaving package parts', async () => {
    const s = await openPptxSession(bytes);
    const bad: PptxOp = { op: 'addImage', slide: 1, bounds, data, crop: { left: 0.7, right: 0.6 } };
    await expect(apply(s, bad)).rejects.toThrow(/Crop/);
    expect(s.getRevision()).toBe(0);
    const block = blocks(s).find((b) => b.kind === 'shape')!.id;
    const result = await s.apply(
      [
        bad,
        { op: 'setHyperlink', block, url: 'javascript:void(0)' },
        { op: 'setTransition', slide: 2, effect: 'cut' },
      ],
      { onRefusal: 'skip' },
    );
    expect(result.refused.map((v) => v.index)).toEqual([0, 1]);
    expect(s.getRevision()).toBe(1);
    expect(Object.keys(unzipSync(await s.exportBytes())).sort()).toEqual(
      Object.keys(unzipSync(bytes)).sort(),
    );
  });
  it('reports shared theme edits on all affected slides and reverts them', async () => {
    const s = await openPptxSession(bytes);
    const affected: string[] = [];
    s.subscribe((e) => affected.push(...e.touched));
    await s.apply([{ op: 'setTheme', slide: 1, colors: { accent1: 'ABCDEF' } }], {
      group: 'theme',
    });
    const base = unzipSync(bytes);
    const next = unzipSync(await s.exportBytes());
    const changed = Object.keys(base).filter(
      (name) => Buffer.compare(base[name]!, next[name]!) !== 0,
    );
    expect(changed).toEqual([s.getModel().themes[0]!.id]);
    expect(affected).toEqual(expect.arrayContaining([blocks(s, 1)[0]!.id, blocks(s, 2)[0]!.id]));
    await apply(s, { op: 'setTransition', slide: 2, effect: 'fade' });
    await s.revert('theme');
    expect(s.getModel().slides[1]?.transition?.effect?.kind).toBe('fade');
    expect(s.getModel().themes[0]?.colors).toEqual(
      (await openPptxSession(bytes)).getModel().themes[0]?.colors,
    );
  });
});
