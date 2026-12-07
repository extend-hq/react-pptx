import type {
  GroupNode,
  PresentationDocument,
  PresentationSearchResult,
  ShapeNode,
  SlideNode,
} from '@extend-ai/react-pptx-model';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { NormalizedPresentationViewer } from './normalized-viewer';

const presentation: PresentationDocument = {
  format: 'pptx',
  size: { widthEmu: 9_144_000, heightEmu: 6_858_000 },
  slides: [{ id: 'slide-1', index: 0, nodes: [] }],
  masters: [],
  layouts: [],
  themes: [],
  assets: {},
  warnings: [],
};

const transform = { x: 0, y: 0, width: 1_000_000, height: 500_000 };

function shape(
  id: string,
  text: string,
  options: Partial<Omit<ShapeNode, 'id' | 'type' | 'transform' | 'geometry' | 'paragraphs'>> = {},
): ShapeNode {
  return {
    id,
    type: 'shape',
    transform,
    geometry: { preset: 'rect' },
    paragraphs: [{ runs: [{ text }] }],
    ...options,
  };
}

function presentationWithSlides(count: number, nodes: ShapeNode[] = []): PresentationDocument {
  return {
    ...presentation,
    slides: Array.from({ length: count }, (_, index) => ({
      id: `slide-${index + 1}`,
      index,
      nodes: nodes.map((node) => ({ ...node })),
    })),
  };
}

describe('normalized viewer scrolling', () => {
  afterEach(() => {
    document.body.replaceChildren();
    vi.restoreAllMocks();
    vi.unstubAllGlobals();
  });

  it('drives virtualization from a host-owned custom scroll element', async () => {
    const hostScrollArea = document.createElement('div');
    const container = document.createElement('div');
    document.body.append(hostScrollArea, container);
    const hostListeners: string[] = [];
    const containerListeners: string[] = [];
    const hostAddEventListener = hostScrollArea.addEventListener.bind(hostScrollArea);
    hostScrollArea.addEventListener = ((type: string, ...rest: [never, never?]) => {
      hostListeners.push(type);
      return hostAddEventListener(type, ...rest);
    }) as typeof hostScrollArea.addEventListener;
    const containerAddEventListener = container.addEventListener.bind(container);
    container.addEventListener = ((type: string, ...rest: [never, never?]) => {
      containerListeners.push(type);
      return containerAddEventListener(type, ...rest);
    }) as typeof container.addEventListener;
    const viewer = new NormalizedPresentationViewer(container, presentation);

    await viewer.renderList({ enabled: true, scrollElement: hostScrollArea });

    expect(hostListeners).toContain('scroll');
    expect(containerListeners).not.toContain('scroll');
    viewer.destroy();
    hostScrollArea.remove();
    container.remove();
  });

  it('resolves responsive zoom from external and viewer content-box padding', async () => {
    const hostScrollArea = document.createElement('div');
    const container = document.createElement('div');
    hostScrollArea.append(container);
    document.body.append(hostScrollArea);
    hostScrollArea.style.padding = '20px';
    container.style.padding = '20px';
    Object.defineProperties(hostScrollArea, {
      clientWidth: { configurable: true, value: 1_040 },
      clientHeight: { configurable: true, value: 680 },
    });
    const viewer = new NormalizedPresentationViewer(container, presentation);

    await viewer.setZoom('fit-width');
    await viewer.renderList({ enabled: false, scrollElement: hostScrollArea });
    const wrapper = container.querySelector<HTMLElement>('[data-rpv-slide-wrapper]')!;
    expect(wrapper.style.width).toBe('960px');
    expect(viewer.resolvedZoomPercent).toBe(100);

    await viewer.setZoom('fit-page');
    expect(Number.parseFloat(wrapper.style.width)).toBeCloseTo(800, 6);
    expect(viewer.resolvedZoomPercent).toBeCloseTo(83.333, 3);

    viewer.destroy();
    hostScrollArea.remove();
  });

  it('uses its viewport by default and reports the centered slide while scrolling', async () => {
    const container = document.createElement('div');
    container.scrollTop = 500;
    document.body.append(container);
    const threeSlides: PresentationDocument = {
      ...presentation,
      slides: [0, 1, 2].map((index) => ({ id: `slide-${index + 1}`, index, nodes: [] })),
    };
    const changes: number[] = [];
    const viewer = new NormalizedPresentationViewer(container, threeSlides, {
      onSlideChange: (index) => changes.push(index),
    });

    await viewer.renderList({ enabled: true });

    expect(container.scrollTop).toBe(0);
    expect(viewer.currentSlideIndex).toBe(0);
    // Slides are 720px tall (960px natural width fits the 800px fallback
    // viewport at scale 1 in jsdom) with a 24px gap: stride 744px.
    container.scrollTop = 744 + 120;
    container.dispatchEvent(new Event('scroll'));
    await Promise.resolve();
    expect(viewer.currentSlideIndex).toBe(1);
    expect(changes).toEqual([0, 1]);
    viewer.destroy();
    container.remove();
  });

  it('keeps slides at fixed absolute offsets so mounting never shifts layout', async () => {
    const container = document.createElement('div');
    document.body.append(container);
    const viewer = new NormalizedPresentationViewer(container, presentationWithSlides(4));

    await viewer.renderList({ enabled: true });

    const sizer = container.querySelector<HTMLElement>('[data-rpv-virtual-sizer]')!;
    expect(sizer.style.position).toBe('relative');
    expect(sizer.style.height).toBe(`${4 * 744 - 24}px`);
    const items = [...container.querySelectorAll<HTMLElement>('[data-rpv-list-item]')];
    expect(items).toHaveLength(4);
    items.forEach((item, index) => {
      expect(item.style.position).toBe('absolute');
      expect(item.style.height).toBe('720px');
      expect(item.style.transform).toBe(`translateY(${index * 744}px)`);
    });
    viewer.destroy();
    container.remove();
  });

  it('reports slide unmounts when replacing and destroying normalized slides', async () => {
    const container = document.createElement('div');
    const unmounted: number[] = [];
    const viewer = new NormalizedPresentationViewer(container, presentation, {
      onSlideUnmounted: (index) => unmounted.push(index),
    });

    await viewer.renderSlide(0);
    await viewer.renderSlide(0);
    expect(unmounted).toEqual([0]);

    viewer.destroy();
    expect(unmounted).toEqual([0, 0]);
  });

  it('disposes thumbnail handles once and also cleans them up on destroy', () => {
    const container = document.createElement('div');
    const firstTarget = document.createElement('div');
    const secondTarget = document.createElement('div');
    const unmounted: number[] = [];
    const viewer = new NormalizedPresentationViewer(container, presentation, {
      onSlideUnmounted: (index) => unmounted.push(index),
    });

    const first = viewer.renderThumbnailToContainer(0, firstTarget);
    viewer.renderThumbnailToContainer(0, secondTarget);
    first.dispose();
    first.dispose();
    expect(unmounted).toEqual([0]);

    viewer.destroy();
    expect(unmounted).toEqual([0, 0]);
  });

  it('keeps continuous mode mounted when zoom or fit changes', async () => {
    const container = document.createElement('div');
    const viewer = new NormalizedPresentationViewer(container, presentation);

    await viewer.renderList({ enabled: false });
    expect(container.querySelectorAll('[data-rpv-list-item]')).toHaveLength(1);

    await viewer.setZoom(125);
    expect(container.querySelectorAll('[data-rpv-list-item]')).toHaveLength(1);
    expect(container.querySelector<HTMLElement>('[data-rpv-slide-wrapper]')?.style.width).toBe(
      '1200px',
    );

    await viewer.setFitMode('none');
    expect(container.querySelectorAll('[data-rpv-list-item]')).toHaveLength(1);
    viewer.destroy();
  });
});

describe('normalized viewer safety and fidelity', () => {
  afterEach(() => {
    document.body.replaceChildren();
    vi.restoreAllMocks();
    vi.unstubAllGlobals();
  });

  it('exposes hidden-slide metadata on normalized slide sections', async () => {
    const documentModel: PresentationDocument = {
      ...presentation,
      slides: [
        { id: 'hidden-slide', index: 0, hidden: true, nodes: [] },
        { id: 'visible-slide', index: 1, nodes: [] },
      ],
    };
    const container = document.createElement('div');
    const viewer = new NormalizedPresentationViewer(container, documentModel);

    await viewer.renderSlide(0);
    expect(
      container.querySelector<HTMLElement>('[data-rpv-slide-index="0"]')?.dataset.rpvSlideHidden,
    ).toBe('true');

    await viewer.renderSlide(1);
    expect(
      container.querySelector<HTMLElement>('[data-rpv-slide-index="1"]')?.dataset.rpvSlideHidden,
    ).toBe('false');
    viewer.destroy();
  });

  it('renders only allowlisted model hyperlinks as anchors', async () => {
    const documentModel: PresentationDocument = {
      ...presentation,
      slides: [
        {
          id: 'slide-1',
          index: 0,
          nodes: [
            shape('safe-node', 'Safe node', { hyperlink: 'https://example.com/path' }),
            shape('unsafe-node', 'Unsafe node', { hyperlink: 'javascript:alert(1)' }),
            {
              ...shape('run-links', ''),
              paragraphs: [
                {
                  runs: [
                    { text: 'Relative', hyperlink: '../guide' },
                    { text: 'Hash', hyperlink: '#section' },
                    { text: 'Mail', hyperlink: 'mailto:test@example.com' },
                    { text: 'Unsafe', hyperlink: 'data:text/html,bad' },
                  ],
                },
              ],
            },
          ],
        },
      ],
    };
    const container = document.createElement('div');
    const viewer = new NormalizedPresentationViewer(container, documentModel);

    await viewer.renderSlide(0);

    expect(container.querySelector('[data-rpv-node-id="safe-node"]')).toBeInstanceOf(
      HTMLAnchorElement,
    );
    expect(
      container.querySelector<HTMLElement>('[data-rpv-node-id="safe-node"]')!.style.textDecoration,
    ).toBe('none');
    expect(container.querySelector('[data-rpv-node-id="unsafe-node"]')).not.toBeInstanceOf(
      HTMLAnchorElement,
    );
    const links = [
      ...container.querySelectorAll<HTMLAnchorElement>('[data-rpv-node-id="run-links"] a'),
    ];
    expect(links.map((link) => link.getAttribute('href'))).toEqual([
      '../guide',
      '#section',
      'mailto:test@example.com',
    ]);
    expect(links.every((link) => link.style.textDecoration === 'none')).toBe(true);
    expect(links.every((link) => link.style.color === 'inherit')).toBe(true);
    expect(
      [...container.querySelectorAll('[data-rpv-node-id="run-links"] span')].some(
        (node) => node.textContent === 'Unsafe',
      ),
    ).toBe(true);
    expect(container.innerHTML).not.toContain('javascript:');
    expect(container.innerHTML).not.toContain('data:text/html');
    viewer.destroy();
  });

  it('uses natural EMU dimensions and rejects model-provided CSS injection', async () => {
    const documentModel: PresentationDocument = {
      ...presentation,
      size: { widthEmu: 4_762_500, heightEmu: 2_857_500 },
      slides: [
        {
          id: 'slide-1',
          index: 0,
          background: { type: 'solid', color: { value: 'url(https://evil.example/x)' } },
          nodes: [
            {
              ...shape('malicious-shape', 'Unsafe color'),
              fill: { type: 'solid', color: { value: 'var(--attacker)' } },
              textInsets: { top: 95_250, right: 190_500, bottom: 285_750, left: 381_000 },
              paragraphs: [
                { runs: [{ text: 'Unsafe color', color: { value: 'url(javascript:bad)' } }] },
              ],
            },
            {
              id: 'chart',
              type: 'chart',
              transform: { x: 1_000_000, y: 0, width: 1_000_000, height: 500_000 },
              chartType: 'bar',
              series: [{ values: [2], color: { value: 'var(--attacker)' } }],
            },
          ],
        },
      ],
    };
    const container = document.createElement('div');
    const viewer = new NormalizedPresentationViewer(container, documentModel);

    await viewer.renderSlide(0);

    const slide = container.querySelector<HTMLElement>('[data-rpv-slide-index="0"]')!;
    const maliciousShape = container.querySelector<HTMLElement>(
      '[data-rpv-node-id="malicious-shape"]',
    )!;
    const maliciousTextBody = maliciousShape.querySelector<HTMLElement>('[data-rpv-text-body]')!;
    expect(slide.style.width).toBe('500px');
    expect(slide.style.height).toBe('300px');
    expect(maliciousTextBody.style.padding).toBe('10px 20px 30px 40px');
    expect(`${slide.style.background} ${maliciousShape.style.background}`).not.toMatch(
      /evil|url|var/i,
    );
    expect(
      container.querySelector<HTMLElement>('[data-rpv-node-id="malicious-shape"] span')?.style
        .color,
    ).toBe('');
    expect(
      container.querySelector('rect[data-rpv-chart-series]')?.getAttribute('fill'),
    ).toBe('#4472c4');
    expect(container.innerHTML).not.toMatch(/attacker|javascript:bad|evil\.example/i);
    viewer.destroy();
  });

  it('maps DrawingML text metrics, wrapping, insets, and normal autofit to CSS', async () => {
    const documentModel: PresentationDocument = {
      ...presentation,
      slides: [
        {
          id: 'slide-1',
          index: 0,
          nodes: [
            {
              ...shape('text-layout', ''),
              autofit: { mode: 'normal', fontScale: 0.8, lineSpacingReduction: 0.1 },
              textWrap: 'none',
              spaceFirstLastParagraph: false,
              paragraphs: [
                {
                  runs: [
                    {
                      text: 'Scaled text',
                      fontSizePt: 20,
                      characterSpacingPt: 1.5,
                    },
                  ],
                  lineSpacing: { unit: 'percent', value: 1 },
                  spaceBefore: { unit: 'points', value: 9 },
                  marginLeftEmu: 95_250,
                  indentEmu: -47_625,
                },
                {
                  runs: [{ text: 'Exact spacing' }],
                  lineSpacing: { unit: 'points', value: 20 },
                },
                {
                  runs: [{ text: 'Reduced default spacing' }],
                  spaceAfter: { unit: 'points', value: 7 },
                },
              ],
            },
          ],
        },
      ],
    };
    const container = document.createElement('div');
    const viewer = new NormalizedPresentationViewer(container, documentModel);

    await viewer.renderSlide(0);

    const body = container.querySelector<HTMLElement>('[data-rpv-text-body]')!;
    const content = container.querySelector<HTMLElement>('[data-rpv-text-content]')!;
    const textNode = container.querySelector<HTMLElement>('[data-rpv-node-id="text-layout"]')!;
    const paragraphs = [...container.querySelectorAll<HTMLElement>('[data-rpv-text-paragraph]')];
    const scaledRun = paragraphs[0]!.querySelector<HTMLElement>('span')!;
    expect(body.style.padding).toBe('4.8px 9.6px');
    expect(textNode.style.overflowX).toBe('visible');
    expect(textNode.style.overflowY).toBe('visible');
    expect(content.style.whiteSpace).toBe('pre');
    expect(content.style.overflowWrap).toBe('normal');
    expect(paragraphs[0]!.style.lineHeight).toBe('1.035');
    expect(paragraphs[0]!.style.marginTop).toBe('');
    expect(paragraphs[0]!.style.marginLeft).toBe('10px');
    expect(paragraphs[0]!.style.textIndent).toBe('-5px');
    expect(paragraphs[1]!.style.lineHeight).toBe('20pt');
    expect(paragraphs[2]!.style.lineHeight).toBe('1.035');
    expect(paragraphs[2]!.style.marginBottom).toBe('');
    expect(scaledRun.style.fontSize).toBe('16pt');
    expect(scaledRun.style.letterSpacing).toBe('1.5pt');
    viewer.destroy();
  });

  it('grows shape-autofit text boxes and keeps body rotation independent from vertical flow', async () => {
    const documentModel: PresentationDocument = {
      ...presentation,
      slides: [
        {
          id: 'slide-1',
          index: 0,
          nodes: [
            {
              ...shape('growing-text', ''),
              autofit: { mode: 'shape' },
              textRotation: 90,
              paragraphs: [
                {
                  bullet: { kind: 'character', value: '•', sizePercent: 0.5 },
                  runs: [{ text: 'Growing text', fontSizePt: 20 }],
                },
              ],
            },
          ],
        },
      ],
    };
    const container = document.createElement('div');
    const viewer = new NormalizedPresentationViewer(container, documentModel);

    await viewer.renderSlide(0);

    const node = container.querySelector<HTMLElement>('[data-rpv-node-id="growing-text"]')!;
    const body = node.querySelector<HTMLElement>('[data-rpv-text-body]')!;
    const bullet = node.querySelector<HTMLElement>('[data-rpv-bullet]')!;
    expect(node.style.height).toBe('auto');
    expect(node.style.minHeight).toBe(`${(transform.height / presentation.size.heightEmu) * 100}%`);
    expect(body.style.position).toBe('relative');
    expect(body.style.transform).toBe('rotate(90deg)');
    expect(body.style.writingMode).toBe('');
    expect(bullet.style.fontSize).toBe('10pt');
    viewer.destroy();
  });

  it('converts gradient vectors and sorts DrawingML stops by position', async () => {
    const documentModel: PresentationDocument = {
      ...presentation,
      slides: [
        {
          id: 'slide-1',
          index: 0,
          nodes: [
            {
              ...shape('gradient', ''),
              fill: {
                type: 'gradient',
                angle: 90,
                stops: [
                  { position: 1, color: { value: '#ffffff' } },
                  { position: 0, color: { value: '#000000' } },
                ],
              },
            },
          ],
        },
      ],
    };
    const container = document.createElement('div');
    const viewer = new NormalizedPresentationViewer(container, documentModel);

    await viewer.renderSlide(0);

    const background = container.querySelector<HTMLElement>('[data-rpv-node-id="gradient"]')!.style
      .background;
    expect(background).toContain('linear-gradient(180deg');
    expect(background).toMatch(
      /(?:#000000|rgb\(0, 0, 0\)) 0%.*(?:#ffffff|rgb\(255, 255, 255\)) 100%/i,
    );
    viewer.destroy();
  });

  it('isolates image-fill opacity and renders normalized custom geometry as SVG', async () => {
    const documentModel: PresentationDocument = {
      ...presentation,
      assets: {
        picture: {
          id: 'picture',
          contentType: 'image/png',
          byteLength: 1,
          url: 'data:image/png;base64,AA==',
        },
      },
      slides: [
        {
          id: 'slide-1',
          index: 0,
          nodes: [
            {
              ...shape('transparent-fill', 'Foreground text'),
              fill: {
                type: 'image',
                assetId: 'picture',
                mode: 'stretch',
                opacity: 0.14,
              },
            },
            {
              id: 'custom-path',
              type: 'shape',
              transform: { ...transform, x: 1_500_000 },
              geometry: { path: 'M 0 0 L 1 0.5 L 0 1 Z' },
              fill: { type: 'solid', color: { value: '#ff0000' } },
              line: { color: { value: '#000000' }, width: 2 },
              paragraphs: [],
            },
            {
              id: 'heart-preset',
              type: 'shape',
              transform: { ...transform, x: 3_000_000 },
              geometry: { preset: 'heart' },
              fill: { type: 'solid', color: { value: '#ff0000' } },
              line: { color: { value: '#4472c4' }, width: 1 },
              paragraphs: [],
            },
            {
              id: 'straight-connector',
              type: 'shape',
              transform: { ...transform, x: 4_500_000 },
              geometry: { preset: 'straightConnector1' },
              line: { color: { value: '#ffffff' }, width: 1 },
              paragraphs: [],
            },
            {
              id: 'vertical-connector',
              type: 'shape',
              transform: { ...transform, x: 5_500_000, width: 0 },
              geometry: { preset: 'straightConnector1' },
              line: { color: { value: '#000000' }, width: 1 },
              paragraphs: [],
            },
            {
              id: 'diagonal-stripe',
              type: 'shape',
              transform: { ...transform, x: 6_000_000 },
              geometry: { preset: 'diagStripe' },
              fill: { type: 'solid', color: { value: '#4472c4' } },
              paragraphs: [],
            },
          ],
        },
      ],
    };
    const container = document.createElement('div');
    const viewer = new NormalizedPresentationViewer(container, documentModel);

    await viewer.renderSlide(0);

    const fillLayer = container.querySelector<HTMLElement>(
      '[data-rpv-node-id="transparent-fill"] [data-rpv-image-fill]',
    )!;
    expect(fillLayer.style.opacity).toBe('0.14');
    expect(fillLayer.style.backgroundImage).toContain('data:image/png');
    const svg = container.querySelector<SVGSVGElement>(
      '[data-rpv-node-id="custom-path"] [data-rpv-custom-geometry]',
    )!;
    const path = svg.querySelector('path')!;
    expect(svg.getAttribute('viewBox')).toBe('0 0 1 1');
    expect(path.getAttribute('d')).toBe('M 0 0 L 1 0.5 L 0 1 Z');
    expect(path.style.fill).toMatch(/#ff0000|rgb\(255, 0, 0\)/i);
    expect(path.style.strokeWidth).toBe('2px');
    const heartPath = container.querySelector<SVGPathElement>(
      '[data-rpv-node-id="heart-preset"] [data-rpv-custom-geometry] path',
    )!;
    expect(heartPath.getAttribute('d')).toBe(
      'M 0.5 0.25 C 0.7083333333 -0.3333333333 1.5208333333 0.25 0.5 1 C -0.5208333333 0.25 0.2916666667 -0.3333333333 0.5 0.25 Z',
    );
    expect(heartPath.style.fill).toMatch(/#ff0000|rgb\(255, 0, 0\)/i);
    const connectorPath = container.querySelector<SVGPathElement>(
      '[data-rpv-node-id="straight-connector"] [data-rpv-custom-geometry] path',
    )!;
    expect(connectorPath.getAttribute('d')).toBe('M 0 0 L 1 1');
    expect(connectorPath.style.fill).toBe('none');
    expect(connectorPath.style.stroke).toMatch(/#ffffff|rgb\(255, 255, 255\)/i);
    expect(
      container.querySelector<HTMLElement>('[data-rpv-node-id="straight-connector"]')!.style.border,
    ).toBe('');
    const verticalConnector = container.querySelector<SVGSVGElement>(
      '[data-rpv-node-id="vertical-connector"] [data-rpv-custom-geometry]',
    )!;
    expect(verticalConnector.style.width).toBe('1px');
    expect(verticalConnector.style.left).toBe('-0.5px');
    expect(verticalConnector.querySelector('path')!.getAttribute('d')).toBe('M 0.5 0 L 0.5 1');
    expect(
      container.querySelector<HTMLElement>('[data-rpv-node-id="diagonal-stripe"]')!.style.clipPath,
    ).toBe('polygon(0 50%, 50% 0, 100% 0, 0 100%)');
    viewer.destroy();
  });

  it('clips directional arrow presets to their DrawingML silhouettes', async () => {
    const arrows: ShapeNode[] = ['rightArrow', 'leftArrow', 'upArrow', 'downArrow'].map(
      (preset, index) => ({
        ...shape(`arrow-${index}`, ''),
        geometry: { preset },
      }),
    );
    const container = document.createElement('div');
    const viewer = new NormalizedPresentationViewer(container, presentationWithSlides(1, arrows));

    await viewer.renderSlide(0);

    expect(
      container.querySelector<HTMLElement>('[data-rpv-node-id="arrow-0"]')?.style.clipPath,
    ).toBe('polygon(0 25%, 75% 25%, 75% 0, 100% 50%, 75% 100%, 75% 75%, 0 75%)');
    expect(
      container.querySelector<HTMLElement>('[data-rpv-node-id="arrow-1"]')?.style.clipPath,
    ).toContain('polygon(');
    expect(
      container.querySelector<HTMLElement>('[data-rpv-node-id="arrow-2"]')?.style.clipPath,
    ).toContain('polygon(');
    expect(
      container.querySelector<HTMLElement>('[data-rpv-node-id="arrow-3"]')?.style.clipPath,
    ).toContain('polygon(');
    viewer.destroy();
  });

  it('stretches picture fills and expands source-rectangle crops to the full frame', async () => {
    const documentModel: PresentationDocument = {
      ...presentation,
      assets: {
        picture: {
          id: 'picture',
          contentType: 'image/png',
          byteLength: 1,
          url: 'data:image/png;base64,AA==',
        },
      },
      slides: [
        {
          id: 'slide-1',
          index: 0,
          nodes: [
            {
              id: 'plain-image',
              type: 'image',
              transform,
              assetId: 'picture',
              preserveAspectRatio: true,
            },
            {
              id: 'stretched-image',
              type: 'image',
              transform: { ...transform, x: 500_000 },
              assetId: 'picture',
              preserveAspectRatio: false,
            },
            {
              id: 'cropped-image',
              type: 'image',
              transform: { ...transform, x: 1_000_000 },
              assetId: 'picture',
              crop: { top: 0.1, right: 0.2, bottom: 0.3, left: 0.25 },
            },
          ],
        },
      ],
    };
    const container = document.createElement('div');
    const viewer = new NormalizedPresentationViewer(container, documentModel);

    await viewer.renderSlide(0);

    const plain = container.querySelector<HTMLImageElement>(
      '[data-rpv-node-id="plain-image"] img',
    )!;
    const stretched = container.querySelector<HTMLImageElement>(
      '[data-rpv-node-id="stretched-image"] img',
    )!;
    const cropped = container.querySelector<HTMLImageElement>(
      '[data-rpv-node-id="cropped-image"] img',
    )!;
    expect(plain.style.objectFit).toBe('contain');
    expect(stretched.style.objectFit).toBe('fill');
    expect(cropped.style.objectFit).toBe('fill');
    expect(Number.parseFloat(cropped.style.width)).toBeCloseTo(181.818_181_8);
    expect(Number.parseFloat(cropped.style.height)).toBeCloseTo(166.666_666_7);
    expect(Number.parseFloat(cropped.style.left)).toBeCloseTo(-45.454_545_5);
    expect(Number.parseFloat(cropped.style.top)).toBeCloseTo(-16.666_666_7);
    viewer.destroy();
  });

  it('ignores sparse and non-finite chart values instead of emitting invalid SVG geometry', async () => {
    const unsafeValues = [
      1,
      undefined,
      Number.NaN,
      Number.POSITIVE_INFINITY,
      -2,
    ] as unknown as Array<number | null>;
    const documentModel: PresentationDocument = {
      ...presentation,
      slides: [
        {
          id: 'slide-1',
          index: 0,
          nodes: [
            {
              id: 'sparse-chart',
              type: 'chart',
              transform,
              chartType: 'bar',
              series: [{ values: unsafeValues }],
            },
          ],
        },
      ],
    };
    const container = document.createElement('div');
    const viewer = new NormalizedPresentationViewer(container, documentModel);

    await viewer.renderSlide(0);

    const chartMarkup =
      container.querySelector('[data-rpv-node-id="sparse-chart"]')?.innerHTML ?? '';
    expect(chartMarkup.length).toBeGreaterThan(0);
    expect(chartMarkup).not.toContain('NaN');
    expect(chartMarkup).not.toContain('Infinity');
    const bars = [
      ...container.querySelectorAll<SVGRectElement>(
        '[data-rpv-node-id="sparse-chart"] rect[data-rpv-chart-series]',
      ),
    ];
    expect(bars.length).toBeGreaterThanOrEqual(2);
    for (const bar of bars) {
      expect(Number.isFinite(Number(bar.getAttribute('y')))).toBe(true);
      expect(Number.isFinite(Number(bar.getAttribute('height')))).toBe(true);
    }
    // Value -2 spans twice the plot distance of value 1 around the zero line.
    const first = bars.find((bar) => bar.getAttribute('data-rpv-chart-point') === '0')!;
    const last = bars.find((bar) => bar.getAttribute('data-rpv-chart-point') === '4')!;
    expect(Number(last.getAttribute('height'))).toBeCloseTo(
      2 * Number(first.getAttribute('height')),
      5,
    );
    viewer.destroy();
  });

  it('scales positive-only charts from a zero baseline like PowerPoint', async () => {
    const documentModel: PresentationDocument = {
      ...presentation,
      slides: [
        {
          id: 'slide-1',
          index: 0,
          nodes: [
            {
              id: 'positive-chart',
              type: 'chart',
              transform,
              chartType: 'bar',
              series: [{ values: [0.25, 0.5] }],
            },
          ],
        },
      ],
    };
    const container = document.createElement('div');
    const viewer = new NormalizedPresentationViewer(container, documentModel);

    await viewer.renderSlide(0);

    const bars = [
      ...container.querySelectorAll<SVGRectElement>(
        '[data-rpv-node-id="positive-chart"] rect[data-rpv-chart-series]',
      ),
    ];
    expect(bars).toHaveLength(2);
    const heights = bars.map((bar) => Number(bar.getAttribute('height')));
    expect(heights.every((height) => Number.isFinite(height) && height > 0)).toBe(true);
    // 0.5 must render exactly twice as tall as 0.25 measured from the zero baseline.
    expect(heights[1]).toBeCloseTo(2 * heights[0]!, 5);
    viewer.destroy();
  });

  it('renders DrawingML picture recolor effects with CSS and SVG filters', async () => {
    const documentModel: PresentationDocument = {
      ...presentation,
      slides: [
        {
          id: 'slide-1',
          index: 0,
          nodes: [
            {
              id: 'bilevel-image',
              type: 'image',
              transform,
              assetId: 'asset-1',
              effects: { biLevelThreshold: 0.6 },
            },
            {
              id: 'duotone-image',
              type: 'image',
              transform,
              assetId: 'asset-1',
              effects: { duotone: [{ value: '#000000' }, { value: '#4472C4' }] },
            },
            {
              id: 'gray-image',
              type: 'image',
              transform,
              assetId: 'asset-1',
              effects: { grayscale: true, brightness: 0.2, contrast: -0.1 },
            },
          ],
        },
      ],
      assets: {
        'asset-1': {
          id: 'asset-1',
          contentType: 'image/png',
          byteLength: 4,
          data: new Uint8Array([1, 2, 3, 4]),
        },
      },
    };
    const container = document.createElement('div');
    const viewer = new NormalizedPresentationViewer(container, documentModel);

    await viewer.renderSlide(0);

    const biLevel = container.querySelector<HTMLImageElement>(
      '[data-rpv-node-id="bilevel-image"] img',
    )!;
    expect(biLevel.style.filter).toMatch(/^url\("?#rpv-bilevel-\d+"?\)$/);
    const biLevelFilterId = biLevel.style.filter.match(/#(rpv-bilevel-\d+)/)?.[1];
    const biLevelFilter = container.querySelector(`#${biLevelFilterId}`)!;
    expect(biLevelFilter.getAttribute('color-interpolation-filters')).toBe('sRGB');
    const biLevelTable = biLevelFilter
      .querySelector('feComponentTransfer feFuncR')
      ?.getAttribute('tableValues')
      ?.split(' ');
    expect(biLevelTable).toHaveLength(256);
    expect(biLevelTable?.[152]).toBe('0');
    expect(biLevelTable?.[153]).toBe('1');

    const duotone = container.querySelector<HTMLImageElement>(
      '[data-rpv-node-id="duotone-image"] img',
    )!;
    expect(duotone.style.filter).toMatch(/^url\("?#rpv-duotone-\d+"?\)$/);
    const filterId = duotone.style.filter.match(/#(rpv-duotone-\d+)/)?.[1];
    const filterElement = container.querySelector(`#${filterId}`)!;
    expect(
      filterElement.querySelector('feComponentTransfer feFuncB')?.getAttribute('tableValues'),
    ).toBe(`0 ${196 / 255}`);

    const gray = container.querySelector<HTMLImageElement>('[data-rpv-node-id="gray-image"] img')!;
    expect(gray.style.filter).toBe('grayscale(1) brightness(1.2) contrast(0.9)');
    viewer.destroy();
  });

  it('applies table-cell text margins, vertical alignment, and rotation', async () => {
    const documentModel: PresentationDocument = {
      ...presentation,
      slides: [
        {
          id: 'slide-1',
          index: 0,
          nodes: [
            {
              id: 'table-layout',
              type: 'table',
              transform,
              rowHeights: [500_000],
              rows: [
                [
                  {
                    verticalAlignment: 'bottom',
                    textRotation: 270,
                    textInsets: {
                      top: 95_250,
                      right: 190_500,
                      bottom: 285_750,
                      left: 381_000,
                    },
                    paragraphs: [{ runs: [{ text: 'Rotated cell' }] }],
                  },
                ],
              ],
            },
          ],
        },
      ],
    };
    const container = document.createElement('div');
    const viewer = new NormalizedPresentationViewer(container, documentModel);

    await viewer.renderSlide(0);

    const cell = container.querySelector<HTMLTableCellElement>('td')!;
    const body = cell.querySelector<HTMLElement>('[data-rpv-table-text-body]')!;
    expect(cell.style.verticalAlign).toBe('bottom');
    expect(cell.style.padding).toBe('0px');
    expect(cell.style.border).toBe('');
    expect(body.style.padding).toBe('10px 20px 30px 40px');
    expect(body.style.position).toBe('absolute');
    expect(body.style.justifyContent).toBe('flex-end');
    expect(body.style.writingMode).toBe('vertical-rl');
    expect(body.style.transform).toBe('rotate(180deg)');
    viewer.destroy();
  });

  it('caches binary asset URLs by asset id and revokes them on destroy', async () => {
    const createObjectURL = vi.fn(() => 'blob:shared');
    const revokeObjectURL = vi.fn();
    vi.stubGlobal('URL', { createObjectURL, revokeObjectURL });
    const documentModel: PresentationDocument = {
      ...presentation,
      assets: {
        shared: {
          id: 'shared',
          contentType: 'image/png',
          byteLength: 3,
          data: new Uint8Array([1, 2, 3]),
        },
      },
      slides: [
        {
          id: 'slide-1',
          index: 0,
          nodes: [0, 1].map((index) => ({
            id: `image-${index}`,
            type: 'image' as const,
            transform: { ...transform, x: index * 1_000_000 },
            assetId: 'shared',
          })),
        },
      ],
    };
    const container = document.createElement('div');
    const viewer = new NormalizedPresentationViewer(container, documentModel);

    await viewer.renderSlide(0);

    expect(createObjectURL).toHaveBeenCalledTimes(1);
    expect(
      [...container.querySelectorAll<HTMLImageElement>('img')].map((image) => image.src),
    ).toEqual(['blob:shared', 'blob:shared']);
    viewer.destroy();
    viewer.destroy();
    expect(revokeObjectURL).toHaveBeenCalledTimes(1);
    expect(revokeObjectURL).toHaveBeenCalledWith('blob:shared');
  });

  it('shares loaded asset URLs across active renderers', async () => {
    const createObjectURL = vi.fn(() => 'blob:shared-renderers');
    const revokeObjectURL = vi.fn();
    vi.stubGlobal('URL', { createObjectURL, revokeObjectURL });
    const documentModel: PresentationDocument = {
      ...presentation,
      assets: {
        shared: {
          id: 'shared',
          contentType: 'image/png',
          byteLength: 3,
          data: new Uint8Array([1, 2, 3]),
        },
      },
      slides: [
        {
          id: 'slide-1',
          index: 0,
          nodes: [
            {
              id: 'image-1',
              type: 'image',
              transform,
              assetId: 'shared',
            },
          ],
        },
      ],
    };
    const first = new NormalizedPresentationViewer(document.createElement('div'), documentModel);
    const second = new NormalizedPresentationViewer(document.createElement('div'), documentModel);

    await first.renderSlide(0);
    await second.renderSlide(0);

    expect(createObjectURL).toHaveBeenCalledTimes(1);
    first.destroy();
    expect(revokeObjectURL).not.toHaveBeenCalled();
    second.destroy();
    expect(revokeObjectURL).toHaveBeenCalledOnce();
  });

  async function renderNodes(nodes: SlideNode[]): Promise<HTMLElement> {
    const container = document.createElement('div');
    const viewer = new NormalizedPresentationViewer(container, {
      ...presentation,
      slides: [{ id: 'slide-1', index: 0, nodes }],
    });
    await viewer.renderSlide(0);
    return container;
  }

  function markers(container: HTMLElement): { text: string; font: string }[] {
    return [...container.querySelectorAll<HTMLElement>('[data-rpv-bullet]')].map((marker) => ({
      text: marker.textContent ?? '',
      font: marker.style.fontFamily,
    }));
  }

  it('draws symbol-font bullets as their Unicode equivalents in the text font', async () => {
    const bulleted = (value: string, fontFamily: string) => ({
      bullet: { kind: 'character' as const, value, fontFamily },
      runs: [{ text: 'Item', fontFamily: 'Calibri' }],
    });
    const container = await renderNodes([
      {
        ...shape('bullets', ''),
        paragraphs: [
          bulleted('§', 'Wingdings'),
          bulleted('¢', 'Wingdings 2'),
          bulleted('·', 'Symbol'),
          bulleted('', 'Wingdings'),
          bulleted('ü', 'wingdings'),
          bulleted('•', 'Arial'),
          // No known equivalent: the character stays in its own font.
          bulleted('A', 'Wingdings'),
        ],
      },
    ]);

    expect(markers(container)).toEqual([
      { text: '▪ ', font: 'Calibri' },
      { text: '■ ', font: 'Calibri' },
      { text: '• ', font: 'Calibri' },
      { text: '▪ ', font: 'Calibri' },
      { text: '✓ ', font: 'Calibri' },
      { text: '• ', font: 'Arial' },
      { text: 'A ', font: 'Wingdings' },
    ]);
  });

  it('draws no bullet or number on a paragraph without text', async () => {
    const character = { kind: 'character' as const, value: '•' };
    const number = { kind: 'number' as const };
    const container = await renderNodes([
      {
        ...shape('lists', ''),
        paragraphs: [
          { bullet: character, runs: [{ text: 'A' }] },
          { bullet: character, runs: [] },
          { bullet: character, runs: [{ text: '' }] },
          { bullet: number, runs: [{ text: 'One' }] },
          { bullet: number, runs: [] },
          { bullet: number, runs: [{ text: 'Two' }] },
        ],
      },
    ]);

    // The empty paragraphs keep a blank marker box, which holds the line open.
    expect(markers(container).map((marker) => marker.text)).toEqual([
      '• ',
      ' ',
      ' ',
      '1. ',
      ' ',
      '2. ',
    ]);
  });

  it('draws superscript and subscript runs at two thirds of their size', async () => {
    const container = await renderNodes([
      {
        ...shape('scripts', ''),
        paragraphs: [
          {
            runs: [
              { text: '15', fontSizePt: 28, baseline: 30 },
              { text: 'N', fontSizePt: 28 },
              { text: '4', baseline: -25 },
            ],
          },
        ],
      },
    ]);
    const run = (text: string) =>
      [...container.querySelectorAll<HTMLElement>('span')].find(
        (span) => span.textContent === text,
      )!;

    expect(run('15').style.verticalAlign).toBe('super');
    expect(run('15').style.fontSize).toMatch(/pt$/);
    expect(Number.parseFloat(run('15').style.fontSize)).toBeCloseTo((28 * 2) / 3, 5);
    expect(run('15').style.lineHeight).toBe('0');
    expect(run('N').style.fontSize).toBe('28pt');
    expect(run('4').style.verticalAlign).toBe('sub');
    expect(run('4').style.fontSize).toMatch(/em$/);
    expect(Number.parseFloat(run('4').style.fontSize)).toBeCloseTo(2 / 3, 5);
  });

  it('draws the highlight colour behind a run', async () => {
    const container = await renderNodes([
      {
        ...shape('highlight', ''),
        paragraphs: [
          {
            runs: [
              { text: 'plain' },
              { text: 'badge', color: { value: '#FFFFFF' }, highlight: { value: '#A9A9A9' } },
            ],
          },
        ],
      },
    ]);
    const run = (text: string) =>
      [...container.querySelectorAll<HTMLElement>('span')].find(
        (span) => span.textContent === text,
      )!;
    const expected = document.createElement('span');
    expected.style.backgroundColor = '#A9A9A9';

    expect(run('badge').style.backgroundColor).toBe(expected.style.backgroundColor);
    expect(run('plain').style.backgroundColor).toBe('');
  });

  it('keeps text readable inside flipped shapes and groups', async () => {
    const group = (id: string, flips: Partial<GroupNode['transform']>, children: SlideNode[]) =>
      ({ id, type: 'group', transform: { ...transform, ...flips }, children }) satisfies GroupNode;
    const container = await renderNodes([
      group('flip-h', { flipHorizontal: true }, [shape('in-flip-h', 'A')]),
      group('flip-v', { flipVertical: true }, [shape('in-flip-v', 'B')]),
      group('flip-both', { flipHorizontal: true, flipVertical: true }, [shape('in-flip-both', 'C')]),
      group('outer', { flipHorizontal: true }, [
        group('inner', { flipHorizontal: true }, [shape('in-nested', 'D')]),
      ]),
      { ...shape('own-flip', 'E'), transform: { ...transform, flipHorizontal: true } },
      shape('plain', 'F'),
    ]);
    const node = (id: string) =>
      container.querySelector<HTMLElement>(`[data-rpv-node-id="${id}"]`)!;
    // The transform between a shape's element and its text body.
    const textFrameTransform = (id: string) => {
      const body = node(id).querySelector<HTMLElement>('[data-rpv-text-body]')!;
      return body.parentElement === node(id) ? '' : body.parentElement!.style.transform;
    };

    // The group still mirrors its children's geometry.
    expect(node('flip-h').style.transform).toBe('rotate(0deg) scaleX(-1)');
    // One more flip of the text frame turns the mirror image back into text:
    // readable in a horizontal flip, upside down in a vertical one.
    expect(textFrameTransform('in-flip-h')).toBe('scaleX(-1)');
    expect(textFrameTransform('in-flip-v')).toBe('scaleX(-1)');
    // A half turn and a double flip are not mirror images.
    expect(textFrameTransform('in-flip-both')).toBe('');
    expect(textFrameTransform('in-nested')).toBe('');
    expect(textFrameTransform('own-flip')).toBe('scaleX(-1)');
    expect(textFrameTransform('plain')).toBe('');
  });
});

describe('normalized viewer generations and windowing', () => {
  afterEach(() => {
    document.body.replaceChildren();
    vi.restoreAllMocks();
    vi.unstubAllGlobals();
  });

  it('unmounts slides outside overscan and mounts navigation targets', async () => {
    const container = document.createElement('div');
    document.body.append(container);
    const changes: number[] = [];
    const unmounted: number[] = [];
    const viewer = new NormalizedPresentationViewer(container, presentationWithSlides(8), {
      onSlideChange: (index) => changes.push(index),
      onSlideUnmounted: (index) => unmounted.push(index),
    });

    // 720px slides + 24px gap against the 600px fallback viewport; overscan 0
    // keeps the mounted window tight around the visible slide.
    await viewer.renderList({ enabled: true, overscanViewport: 0 });

    const items = [...container.querySelectorAll<HTMLElement>('[data-rpv-list-item]')];
    expect(items).toHaveLength(8);
    expect(items[0]!.querySelector('[data-rpv-slide-wrapper]')).not.toBeNull();
    expect(items[4]!.querySelector('[data-rpv-slide-wrapper]')).toBeNull();

    container.scrollTop = 4 * 744;
    container.dispatchEvent(new Event('scroll'));
    await Promise.resolve();
    expect(items[4]!.querySelector('[data-rpv-slide-wrapper]')).not.toBeNull();
    expect(items[0]!.querySelector('[data-rpv-slide-wrapper]')).toBeNull();
    expect(unmounted).toContain(0);
    expect(viewer.currentSlideIndex).toBe(4);

    await viewer.goToSlide(6);
    expect(items[6]!.querySelector('[data-rpv-slide-wrapper]')).not.toBeNull();
    expect(changes).toEqual([0, 4, 6]);
    viewer.destroy();
    container.remove();
  });

  it('does not move the viewport when navigating to the already-current slide', async () => {
    const container = document.createElement('div');
    document.body.append(container);
    const scrollTo = vi.fn();
    container.scrollTo = scrollTo as unknown as typeof container.scrollTo;
    const viewer = new NormalizedPresentationViewer(container, presentationWithSlides(3));

    await viewer.renderList({ enabled: true });
    scrollTo.mockClear();

    // Controlled hosts echo the visible slide back while the user scrolls;
    // re-navigating to it must not snap the scroll position.
    await viewer.goToSlide(0);
    expect(scrollTo).not.toHaveBeenCalled();

    await viewer.goToSlide(2);
    expect(scrollTo).toHaveBeenCalled();
    expect(viewer.currentSlideIndex).toBe(2);
    viewer.destroy();
    container.remove();
  });

  it('updates windowed slide geometry in place when zoom changes', async () => {
    const container = document.createElement('div');
    document.body.append(container);
    const rendered: number[] = [];
    const unmounted: number[] = [];
    const viewer = new NormalizedPresentationViewer(container, presentationWithSlides(8), {
      onSlideRendered: (index) => rendered.push(index),
      onSlideUnmounted: (index) => unmounted.push(index),
    });

    await viewer.renderList({ enabled: true, overscanViewport: 0 });
    const sizer = container.querySelector<HTMLElement>('[data-rpv-virtual-sizer]')!;
    const items = [...container.querySelectorAll<HTMLElement>('[data-rpv-list-item]')];
    const firstWrapper = items[0]!.querySelector<HTMLElement>('[data-rpv-slide-wrapper]')!;
    const firstSlide = firstWrapper.querySelector<HTMLElement>('[data-rpv-slide-index="0"]')!;
    const initialRendered = [...rendered];

    await viewer.setZoom(200);

    expect(container.querySelector('[data-rpv-virtual-sizer]')).toBe(sizer);
    expect(items[0]!.querySelector('[data-rpv-slide-wrapper]')).toBe(firstWrapper);
    expect(firstWrapper.querySelector('[data-rpv-slide-index="0"]')).toBe(firstSlide);
    expect(firstWrapper.style.width).toBe('1920px');
    expect(firstWrapper.style.height).toBe('1440px');
    expect(firstSlide.style.transform).toBe('scale(2)');
    expect(items[0]!.style.height).toBe('1440px');
    expect(items[1]!.style.transform).toBe('translateY(1464px)');
    expect(sizer.style.height).toBe(`${8 * 1464 - 24}px`);
    expect(rendered).toEqual(initialRendered);
    expect(unmounted).toEqual([]);

    container.scrollTop = 6 * 1464;
    container.dispatchEvent(new Event('scroll'));
    await Promise.resolve();
    const futureWrapper = items[6]!.querySelector<HTMLElement>('[data-rpv-slide-wrapper]')!;
    expect(futureWrapper.style.width).toBe('1920px');
    expect(futureWrapper.style.height).toBe('1440px');
    viewer.destroy();
    container.remove();
  });

  it('keeps an immediate programmatic navigation target anchored while zooming', async () => {
    const container = document.createElement('div');
    Object.defineProperty(container, 'clientHeight', { configurable: true, value: 600 });
    Object.defineProperty(container, 'scrollHeight', {
      configurable: true,
      get: () =>
        Number.parseFloat(
          container.querySelector<HTMLElement>('[data-rpv-virtual-sizer]')?.style.height ?? '0',
        ),
    });
    document.body.append(container);
    const scrollTo = vi.fn();
    container.scrollTo = scrollTo as unknown as typeof container.scrollTo;
    const changes: number[] = [];
    const viewer = new NormalizedPresentationViewer(container, presentationWithSlides(8), {
      onSlideChange: (index) => changes.push(index),
    });

    await viewer.renderList({ enabled: true, overscanViewport: 0 });
    await viewer.goToSlide(6);
    const target = container.querySelector<HTMLElement>('[data-rpv-list-item="6"]')!;
    const targetWrapper = target.querySelector<HTMLElement>('[data-rpv-slide-wrapper]')!;
    scrollTo.mockClear();

    // No synthetic scroll event: this covers zoom arriving before the browser
    // has reported the programmatic navigation offset back to the virtualizer.
    await viewer.setZoom(200);

    expect(viewer.currentSlideIndex).toBe(6);
    expect(changes).toEqual([0, 6]);
    expect(target.querySelector('[data-rpv-slide-wrapper]')).toBe(targetWrapper);
    expect(targetWrapper.style.width).toBe('1920px');
    expect(scrollTo).toHaveBeenLastCalledWith({ top: 6 * 1464 });
    viewer.destroy();
    container.remove();
  });

  it('preserves the reading position within the current slide while zooming', async () => {
    const container = document.createElement('div');
    document.body.append(container);
    const changes: number[] = [];
    const viewer = new NormalizedPresentationViewer(container, presentationWithSlides(8), {
      onSlideChange: (index) => changes.push(index),
    });

    await viewer.renderList({ enabled: true, overscanViewport: 0 });
    container.scrollTop = 4 * 744 + 180;
    container.dispatchEvent(new Event('scroll'));
    await Promise.resolve();
    expect(viewer.currentSlideIndex).toBe(4);
    const target = container.querySelector<HTMLElement>('[data-rpv-list-item="4"]')!;
    const targetWrapper = target.querySelector<HTMLElement>('[data-rpv-slide-wrapper]')!;

    await viewer.setZoom(200);

    expect(viewer.currentSlideIndex).toBe(4);
    expect(changes).toEqual([0, 4]);
    expect(container.scrollTop).toBe(4 * 1464 + 360);
    expect(target.querySelector('[data-rpv-slide-wrapper]')).toBe(targetWrapper);
    expect(targetWrapper.style.width).toBe('1920px');
    viewer.destroy();
    container.remove();
  });

  it('keeps an external viewport fixed when the slide list starts below it', async () => {
    for (const enabled of [true, false]) {
      const scroller = document.createElement('div');
      const container = document.createElement('div');
      scroller.append(container);
      document.body.append(scroller);
      Object.defineProperties(scroller, {
        clientHeight: { configurable: true, value: 600 },
        clientWidth: { configurable: true, value: 960 },
      });
      scroller.scrollTop = 300;
      scroller.getBoundingClientRect = () =>
        ({ top: 0, left: 0, right: 960, bottom: 600, width: 960, height: 600 }) as DOMRect;
      container.getBoundingClientRect = () =>
        ({ top: 200, left: 0, right: 960, bottom: 200, width: 960, height: 0 }) as DOMRect;
      const viewer = new NormalizedPresentationViewer(container, presentationWithSlides(4));

      await viewer.renderList({ enabled, scrollElement: scroller });
      expect(scroller.scrollTop).toBe(300);

      await viewer.setZoom(200);

      expect(scroller.scrollTop).toBe(300);
      viewer.destroy();
      scroller.remove();
    }
  });

  it('finishes deferred navigation when animation frames are suspended', async () => {
    const container = document.createElement('div');
    document.body.append(container);
    const viewer = new NormalizedPresentationViewer(container, presentationWithSlides(5));
    await viewer.renderList({ enabled: true, overscanViewport: 0 });
    const target = container.querySelector<HTMLElement>('[data-rpv-list-item="4"]')!;
    expect(target.querySelector('[data-rpv-slide-wrapper]')).toBeNull();

    const requestFrame = vi.spyOn(window, 'requestAnimationFrame').mockImplementation(() => 42);
    const cancelFrame = vi.spyOn(window, 'cancelAnimationFrame').mockImplementation(() => {});
    try {
      const navigation = viewer.goToSlide(4);

      expect(target.querySelector('[data-rpv-slide-wrapper]')).toBeNull();
      await navigation;

      expect(target.querySelector('[data-rpv-slide-wrapper]')).not.toBeNull();
      expect(requestFrame).toHaveBeenCalled();
      expect(cancelFrame).toHaveBeenCalledWith(42);
    } finally {
      requestFrame.mockRestore();
      cancelFrame.mockRestore();
      viewer.destroy();
      container.remove();
    }
  });

  it('updates a single mounted slide in place for zoom and fit changes', async () => {
    const container = document.createElement('div');
    Object.defineProperty(container, 'clientWidth', { configurable: true, value: 480 });
    const rendered: number[] = [];
    const unmounted: number[] = [];
    const viewer = new NormalizedPresentationViewer(container, presentation, {
      onSlideRendered: (index) => rendered.push(index),
      onSlideUnmounted: (index) => unmounted.push(index),
    });

    await viewer.renderSlide(0);
    const wrapper = container.querySelector<HTMLElement>('[data-rpv-slide-wrapper]')!;
    const slide = container.querySelector<HTMLElement>('[data-rpv-slide-index="0"]')!;
    expect(wrapper.style.width).toBe('480px');

    await viewer.setZoom(200);
    expect(container.querySelector('[data-rpv-slide-wrapper]')).toBe(wrapper);
    expect(container.querySelector('[data-rpv-slide-index="0"]')).toBe(slide);
    expect(wrapper.style.width).toBe('1920px');
    expect(slide.style.transform).toBe('scale(2)');

    await viewer.setFitMode('contain');
    expect(container.querySelector('[data-rpv-slide-wrapper]')).toBe(wrapper);
    expect(wrapper.style.width).toBe('480px');
    expect(slide.style.transform).toBe('scale(0.5)');

    await viewer.setFitMode('none');
    expect(wrapper.style.width).toBe('960px');
    expect(slide.style.transform).toBe('scale(1)');
    expect(rendered).toEqual([0]);
    expect(unmounted).toEqual([]);
    viewer.destroy();
  });

  it('keeps a responsive zoom mode active and preserves the viewport anchor on resize', async () => {
    let width = 480;
    let height = 360;
    let resize: ResizeObserverCallback | undefined;
    class ResizeObserverStub {
      constructor(callback: ResizeObserverCallback) {
        resize = callback;
      }
      observe() {}
      disconnect() {}
      unobserve() {}
    }
    vi.stubGlobal('ResizeObserver', ResizeObserverStub);
    const container = document.createElement('div');
    Object.defineProperties(container, {
      clientWidth: { configurable: true, get: () => width },
      clientHeight: { configurable: true, get: () => height },
    });
    const states: { level: string | number; resolvedZoom: number }[] = [];
    const viewer = new NormalizedPresentationViewer(container, presentation, {
      onZoomChange: (state) => states.push(state),
    });

    await viewer.setZoom('fit-width');
    await viewer.renderSlide(0);
    const wrapper = container.querySelector<HTMLElement>('[data-rpv-slide-wrapper]')!;
    const slide = container.querySelector<HTMLElement>('[data-rpv-slide-index="0"]')!;
    expect(wrapper.style.width).toBe('480px');
    expect(viewer.zoom).toBe('fit-width');
    expect(viewer.resolvedZoomPercent).toBe(50);

    container.scrollTop = 90;
    container.scrollLeft = 20;
    width = 960;
    height = 720;
    resize?.([], {} as ResizeObserver);
    await Promise.resolve();

    expect(container.querySelector('[data-rpv-slide-wrapper]')).toBe(wrapper);
    expect(container.querySelector('[data-rpv-slide-index="0"]')).toBe(slide);
    expect(wrapper.style.width).toBe('960px');
    expect(container.scrollTop).toBe(180);
    expect(container.scrollLeft).toBe(40);
    expect(viewer.zoom).toBe('fit-width');
    expect(viewer.resolvedZoomPercent).toBe(100);
    expect(states.at(-1)).toEqual({ level: 'fit-width', resolvedZoom: 100 });
    viewer.destroy();
  });

  it('uses the responsive scale for virtualized geometry and slide hit targets', async () => {
    let width = 480;
    let height = 360;
    const resizeCallbacks: ResizeObserverCallback[] = [];
    class ResizeObserverStub {
      constructor(callback: ResizeObserverCallback) {
        resizeCallbacks.push(callback);
      }
      observe() {}
      disconnect() {}
      unobserve() {}
    }
    vi.stubGlobal('ResizeObserver', ResizeObserverStub);
    const container = document.createElement('div');
    Object.defineProperties(container, {
      clientWidth: { configurable: true, get: () => width },
      clientHeight: { configurable: true, get: () => height },
    });
    const node = shape('scaled-hit-target', 'Target');
    node.transform = { x: 952_500, y: 952_500, width: 952_500, height: 952_500 };
    const viewer = new NormalizedPresentationViewer(container, presentationWithSlides(3, [node]));

    await viewer.setZoom('automatic');
    await viewer.renderList({ enabled: true, overscanViewport: 0 });
    const firstItem = container.querySelector<HTMLElement>('[data-rpv-list-item="0"]')!;
    const firstWrapper = firstItem.querySelector<HTMLElement>('[data-rpv-slide-wrapper]')!;
    const firstSlide = firstWrapper.querySelector<HTMLElement>('[data-rpv-slide-index="0"]')!;
    const hitTarget = firstSlide.querySelector<HTMLElement>(
      '[data-rpv-node-id="scaled-hit-target"]',
    )!;
    expect(firstItem.style.height).toBe('360px');
    expect(firstWrapper.style.width).toBe('480px');
    expect(firstSlide.style.transform).toBe('scale(0.5)');
    expect(hitTarget.style.left).toBe('10.416666666666668%');

    width = 1_920;
    height = 1_080;
    resizeCallbacks[0]?.([], {} as ResizeObserver);
    await Promise.resolve();

    expect(firstItem.style.height).toBe('720px');
    expect(firstWrapper.style.width).toBe('960px');
    expect(firstSlide.style.transform).toBe('scale(1)');
    expect(hitTarget.style.left).toBe('10.416666666666668%');
    expect(viewer.zoom).toBe('automatic');
    viewer.destroy();
  });

  it('anchors non-windowed zoom from the actual scroll position', async () => {
    const container = document.createElement('div');
    const rendered: number[] = [];
    const viewer = new NormalizedPresentationViewer(container, presentationWithSlides(6), {
      onSlideRendered: (index) => rendered.push(index),
    });

    await viewer.renderList({ enabled: false });
    const fifthItem = container.querySelector<HTMLElement>('[data-rpv-list-item="4"]')!;
    const fifthWrapper = fifthItem.querySelector<HTMLElement>('[data-rpv-slide-wrapper]')!;
    const initialRendered = [...rendered];
    // Non-windowed lists do not use the virtualizer's current-slide tracker.
    container.scrollTop = 4 * 744 + 180;

    await viewer.setZoom(200);

    expect(container.scrollTop).toBe(4 * 1464 + 360);
    expect(fifthItem.querySelector('[data-rpv-slide-wrapper]')).toBe(fifthWrapper);
    expect(fifthWrapper.style.width).toBe('1920px');
    expect(rendered).toEqual(initialRendered);
    viewer.destroy();
  });

  it('mounts and scopes highlights to the result slide as a visible sibling overlay', async () => {
    const repeatedNode = shape('repeated-id', 'Repeated');
    const container = document.createElement('div');
    const viewer = new NormalizedPresentationViewer(
      container,
      presentationWithSlides(2, [repeatedNode]),
    );
    const result: PresentationSearchResult = {
      slideIndex: 1,
      nodeId: 'repeated-id',
      nodeType: 'shape',
      text: 'Repeated',
      matchStart: 0,
      matchEnd: 8,
      snippet: 'Repeated',
    };

    await viewer.renderList({ enabled: true, initialSlides: 1 });
    await viewer.highlightSearchResult(result, { scrollIntoView: false });

    const firstSlide = container.querySelector<HTMLElement>('[data-rpv-slide-index="0"]')!;
    const secondSlide = container.querySelector<HTMLElement>('[data-rpv-slide-index="1"]')!;
    const secondNode = secondSlide.querySelector<HTMLElement>('[data-rpv-node-id="repeated-id"]')!;
    const highlight = secondSlide.querySelector<HTMLElement>('.rpv-search-highlight')!;
    expect(firstSlide.querySelector('.rpv-search-highlight')).toBeNull();
    expect(highlight).not.toBeNull();
    expect(secondNode.contains(highlight)).toBe(false);
    expect(highlight.parentElement).toBe(secondNode.parentElement);
    expect(highlight.style.outline).toContain('#ef8b2c');
    expect(secondNode.style.overflowX).toBe('visible');
    expect(secondNode.style.overflowY).toBe('visible');
    viewer.destroy();
  });

  it('suppresses stale render completion and callbacks after destroy', async () => {
    const changes: number[] = [];
    const container = document.createElement('div');
    const viewer = new NormalizedPresentationViewer(container, presentationWithSlides(2), {
      onSlideChange: (index) => changes.push(index),
    });

    const first = viewer.renderSlide(0);
    const second = viewer.renderSlide(1);
    await Promise.all([first, second]);
    expect(changes).toEqual([1]);

    changes.length = 0;
    const pending = viewer.renderSlide(0);
    viewer.destroy();
    await pending;
    expect(changes).toEqual([]);
    expect(container.childElementCount).toBe(0);
  });

  it('renders an empty presentation without throwing or reporting a slide change', async () => {
    const container = document.createElement('div');
    const onSlideChange = vi.fn();
    const viewer = new NormalizedPresentationViewer(container, presentationWithSlides(0), {
      onSlideChange,
    });

    await expect(viewer.renderSlide()).resolves.toBeUndefined();
    await expect(viewer.renderList()).resolves.toBeUndefined();
    expect(onSlideChange).not.toHaveBeenCalled();
    expect(container.childElementCount).toBe(0);
    viewer.destroy();
  });

  it('honors batchSize when mounting a non-windowed list', async () => {
    const animationFrame = vi
      .spyOn(globalThis, 'requestAnimationFrame')
      .mockImplementation((callback) => {
        callback(0);
        return 1;
      });
    const container = document.createElement('div');
    const viewer = new NormalizedPresentationViewer(container, presentationWithSlides(5));

    await viewer.renderList({ enabled: false, batchSize: 2 });

    expect(animationFrame).toHaveBeenCalledTimes(2);
    expect(container.querySelectorAll('[data-rpv-slide-wrapper]')).toHaveLength(5);
    viewer.destroy();
  });
});
