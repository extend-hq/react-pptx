import type { PresentationDocument, ShapeNode } from '@extend-ai/react-pptx-model';
import { act } from 'react';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { PptxViewerError } from './errors';
import type { ParsedPresentation } from './types';
import {
  createPptxBlockHighlights,
  createPptxViewer,
  PptxViewer,
  type PptxVanillaViewerController,
} from './vanilla';

const slowParse = vi.hoisted(() => ({
  resolve: undefined as ((presentation: unknown) => void) | undefined,
}));

vi.mock('./parse', async (importOriginal) => {
  const actual = await importOriginal<typeof import('./parse')>();
  const errors = await import('./errors');
  return {
    ...actual,
    parsePresentation: vi.fn((source: unknown, options?: unknown) => {
      if (source === 'broken.pptx') {
        return Promise.reject(new errors.PptxViewerError('parse-failed', 'Broken deck.'));
      }
      if (source === 'slow.pptx') {
        return new Promise((resolve) => {
          slowParse.resolve = resolve;
        });
      }
      return actual.parsePresentation(source as never, options as never);
    }),
  };
});

const textShape: ShapeNode = {
  id: 'needle-shape',
  type: 'shape',
  transform: { x: 0, y: 0, width: 1_000_000, height: 500_000 },
  geometry: { preset: 'rect' },
  paragraphs: [{ runs: [{ text: 'Needle in this slide' }] }],
};

function documentModel(title: string, slideCount = 1): PresentationDocument {
  return {
    format: 'pptx',
    size: { widthEmu: 9_144_000, heightEmu: 6_858_000 },
    slides: Array.from({ length: slideCount }, (_, index) => ({
      id: `${title}-slide-${index}`,
      index,
      nodes: index === 0 ? [{ ...textShape }] : [],
    })),
    masters: [],
    layouts: [],
    themes: [],
    assets: {},
    warnings: [],
    metadata: { title },
  };
}

const parsed = (title: string, slideCount = 1): ParsedPresentation => ({
  kind: 'parsed-presentation',
  document: documentModel(title, slideCount),
  warnings: [],
});

async function flushEffects(): Promise<void> {
  await act(async () => {
    await new Promise((resolve) => setTimeout(resolve, 0));
  });
}

async function waitFor(assertion: () => void): Promise<void> {
  let lastError: unknown;
  for (let attempt = 0; attempt < 30; attempt += 1) {
    try {
      assertion();
      return;
    } catch (error) {
      lastError = error;
      await flushEffects();
    }
  }
  throw lastError;
}

describe('createPptxViewer', () => {
  let host: HTMLDivElement;
  let viewer: PptxViewer | undefined;

  async function mount(options?: Parameters<typeof createPptxViewer>[1]): Promise<PptxViewer> {
    await act(async () => {
      viewer = createPptxViewer(host, options);
    });
    return viewer!;
  }

  beforeEach(() => {
    (globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
    vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue(null);
    host = document.createElement('div');
    document.body.append(host);
  });

  afterEach(async () => {
    await act(async () => viewer?.destroy());
    viewer = undefined;
    host.remove();
    vi.restoreAllMocks();
    vi.unstubAllGlobals();
  });

  it('shows the empty state and an idle controller until a source is set', async () => {
    const emptyState = document.createElement('em');
    emptyState.textContent = 'Choose a deck';
    const current = await mount({ emptyState });

    expect(current).toBeInstanceOf(PptxViewer);
    expect(host.firstElementChild).toBe(current.element);
    expect(current.element.querySelector('.rpv-status')?.contains(emptyState)).toBe(true);
    expect(current.getController()).toMatchObject({
      isLoading: false,
      error: null,
      hasPresentation: false,
    });
    expect(current.getController()?.getDocument()).toBeNull();
  });

  it('reports loading, then a ready presentation, and follows navigation', async () => {
    const onReady = vi.fn();
    const onLoad = vi.fn();
    const states: PptxVanillaViewerController[] = [];
    const loadingState = document.createElement('progress');
    const current = await mount({
      source: 'slow.pptx',
      mode: 'slide',
      width: 640,
      loadingState,
      onReady,
      onLoad,
    });
    current.subscribe((controller) => states.push(controller));

    expect(current.getController()).toMatchObject({ isLoading: true, hasPresentation: false });
    expect(current.element.querySelector('.rpv-status')?.contains(loadingState)).toBe(true);
    await act(async () => slowParse.resolve?.(parsed('deck', 3)));
    await waitFor(() => {
      expect(current.getController()).toMatchObject({
        isLoading: false,
        error: null,
        hasPresentation: true,
      });
    });
    expect(onLoad).toHaveBeenCalledTimes(1);
    expect(onReady).toHaveBeenCalledTimes(1);
    expect(current.getController()?.getDocument()?.metadata?.title).toBe('deck');
    expect(states.at(-1)?.hasPresentation).toBe(true);

    const notified = states.length;
    // Destructured methods keep working because the controller is bound.
    const { next } = current.getController()!;
    await act(async () => {
      await next();
    });
    await waitFor(() => {
      expect(current.getController()?.getSlideIndex()).toBe(1);
      expect(states.length).toBeGreaterThan(notified);
      expect(states.at(-1)?.getSlideIndex()).toBe(1);
    });
  });

  it('starts a fresh viewer for a new source and renders the error state', async () => {
    const current = await mount({
      source: documentModel('first'),
      errorState: (error) => `Failed: ${error.message}`,
    });
    await waitFor(() => expect(current.getController()?.hasPresentation).toBe(true));
    const firstRoot = current.element.querySelector('.rpv-root');

    const onError = vi.fn();
    await act(async () => current.setOptions({ source: 'broken.pptx', onError }));
    expect(current.element.querySelector('.rpv-root')).not.toBe(firstRoot);
    await waitFor(() => {
      expect(current.getController()).toMatchObject({ isLoading: false, hasPresentation: false });
      expect(current.getController()?.error).toBeInstanceOf(PptxViewerError);
    });
    expect(onError).toHaveBeenCalledTimes(1);
    expect(current.element.querySelector('.rpv-status--error')?.textContent).toBe(
      'Failed: Broken deck.',
    );

    await act(async () => current.setOptions({ source: null }));
    expect(current.getController()).toMatchObject({ isLoading: false, error: null });
    expect(current.element.querySelector('.rpv-status')?.textContent).toBe(
      'No presentation loaded.',
    );
  });

  it('updates a parsed presentation in place and keeps other options live', async () => {
    const onSlideRendered = vi.fn();
    const current = await mount({ source: parsed('before'), mode: 'slide', width: 640 });
    await waitFor(() => expect(current.getController()?.hasPresentation).toBe(true));
    const viewport = current.element.querySelector('.rpv-viewport');

    await act(async () => current.setOptions({ source: parsed('after'), onSlideRendered }));
    await waitFor(() => {
      expect(current.getController()?.getDocument()?.metadata?.title).toBe('after');
      expect(current.getController()?.hasPresentation).toBe(true);
    });
    expect(current.element.querySelector('.rpv-viewport')).toBe(viewport);

    await act(async () => current.setOptions({ showToolbar: true, className: 'host-class' }));
    expect(current.element.querySelector('.rpv-root')?.classList.contains('host-class')).toBe(true);
    expect(current.element.querySelector('.rpv-toolbar')).not.toBeNull();
    expect(current.element.querySelector('.rpv-viewport')).toBe(viewport);
  });

  it('reloads the configured source', async () => {
    const onLoad = vi.fn();
    const current = await mount({ source: documentModel('reload'), onLoad });
    await waitFor(() => expect(current.getController()?.hasPresentation).toBe(true));

    await act(async () => current.reload());
    await waitFor(() => {
      expect(onLoad).toHaveBeenCalledTimes(2);
      expect(current.getController()?.hasPresentation).toBe(true);
    });
  });

  it('stops notifying and rejects updates after destroy', async () => {
    const current = await mount({ source: documentModel('destroyed') });
    await waitFor(() => expect(current.getController()?.hasPresentation).toBe(true));
    const listener = vi.fn();
    const unsubscribe = current.subscribe(listener);
    expect(listener).toHaveBeenCalledTimes(1);

    await act(async () => current.destroy());
    await flushEffects();
    expect(listener).toHaveBeenCalledTimes(1);
    expect(current.getController()).toBeNull();
    expect(host.childElementCount).toBe(0);
    expect(() => current.setOptions({ showToolbar: true })).toThrow('destroyed');
    expect(() => current.destroy()).not.toThrow();
    unsubscribe();
  });

  it('mounts and removes the block highlight layer', async () => {
    vi.stubGlobal(
      'ResizeObserver',
      class {
        observe() {}
        disconnect() {}
        unobserve() {}
      },
    );
    let highlights: ReturnType<typeof createPptxBlockHighlights> | undefined;
    await act(async () => {
      highlights = createPptxBlockHighlights(host, { color: '#f00' });
    });
    expect(host.querySelector('[data-rpv-block-highlight]')).not.toBeNull();

    await act(async () => highlights!.setOptions({ blocks: [], block: null }));
    await act(async () => highlights!.destroy());
    expect(host.querySelector('[data-rpv-block-highlight]')).toBeNull();
    expect(() => highlights!.setOptions({})).toThrow('destroyed');
  });
});
