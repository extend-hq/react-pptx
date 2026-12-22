import { readFileSync } from 'node:fs';
import { beforeAll, describe, expect, it } from 'vitest';
import type { PresentationDocument, SlideNode } from '@extend-ai/react-pptx-model';

import initialize, { parse_presentation } from '../pkg/pptx_wasm.js';

const read = (path: string) => readFileSync(new URL(path, import.meta.url));

describe('PowerPoint 97-2003 fixture', () => {
  let document: PresentationDocument;
  const nodes = (slide: number): SlideNode[] => document.slides[slide]?.nodes ?? [];
  const runs = (slide: number) =>
    nodes(slide).flatMap((node) =>
      node.type === 'shape' ? (node.paragraphs ?? []).flatMap((paragraph) => paragraph.runs) : [],
    );
  const images = (slide: number) =>
    nodes(slide).flatMap((node) => (node.type === 'image' ? [node] : []));
  const asset = (contentType: string) => {
    const found = Object.values(document.assets).find((item) => item.contentType === contentType);
    if (!found) throw new Error(`Missing ${contentType} asset.`);
    return found;
  };

  beforeAll(async () => {
    await initialize({ module_or_path: read('../pkg/pptx_wasm_bg.wasm') });
    document = parse_presentation(
      read('../../../tests/fixtures/legacy/file-example-250kb.ppt'),
    ) as PresentationDocument;
  });

  it('produces renderable slides and reports degraded features', () => {
    expect(document.format).toBe('ppt');
    expect(document.size).toEqual({ widthEmu: 10_080_625, heightEmu: 7_559_675 });
    expect(document.slides).toHaveLength(3);
    expect(document.slides.every((slide) => slide.nodes.length > 0)).toBe(true);
    expect(document.warnings.map((warning) => warning.code)).toContain('degraded-rendering');
  });

  it('reads slide text without master placeholders', () => {
    const text = [0, 1, 2].flatMap((slide) => runs(slide).map((run) => run.text)).join('\n');
    expect(text).toContain('Lorem ipsum');
    expect(text).toContain('Table');
    expect(text).not.toContain('Click to edit the title text format');
    expect(runs(0).find((run) => run.text === 'Lorem ipsum')).toMatchObject({
      fontFamily: 'Arial',
      fontSizePt: 36,
    });
  });

  it('extracts pictures and keeps their anchors', () => {
    const png = asset('image/png');
    const emf = asset('image/x-emf');
    expect([...(png.data as Uint8Array).subarray(0, 8)]).toEqual([
      0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a,
    ]);
    expect(emf.byteLength).toBe(13_932);
    expect(images(1).map((image) => image.assetId)).toEqual(
      expect.arrayContaining([png.id, emf.id]),
    );
    expect(images(1).find((image) => image.assetId === emf.id)?.transform).toMatchObject({
      x: 1_693_862,
      y: 2_487_612,
      width: 6_865_938,
      height: 3_598_863,
    });
    expect(
      images(0).some((image) => image.assetId === png.id && image.preserveAspectRatio === false),
    ).toBe(true);
  });

  it('keeps table fills and cell geometry', () => {
    const fills = nodes(2).flatMap((node) =>
      node.type === 'shape' && node.fill?.type === 'solid' ? [node.fill.color.value] : [],
    );
    expect(fills.some((color) => ['#B3B3B3', '#CCCCCC', '#E6E6E6'].includes(color))).toBe(true);
    expect(nodes(2).length).toBeGreaterThanOrEqual(50);
  });
});
