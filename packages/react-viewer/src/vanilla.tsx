import * as React from 'react';
import { createRoot } from 'react-dom/client';
import { PptxBlockHighlights, type PptxBlockHighlightsProps } from './block-geometry';
import type { PptxViewerError } from './errors';
import { ReactPptxViewer, viewerShellStyle } from './ReactPptxViewer';
import type {
  ParsedPresentation,
  PptxViewerController,
  PresentationSource,
  ReactPptxViewerProps,
  ViewerZoomState,
} from './types';
import type {
  PptxVanillaBlockHighlights,
  PptxVanillaBlockHighlightsOptions,
  PptxVanillaContent,
  PptxVanillaViewer,
  PptxVanillaViewerController,
  PptxVanillaViewerOptions,
  PptxVanillaViewerOptionsUpdate,
} from './vanilla-types';

export { PptxViewerError } from './errors';
export type { PptxViewerErrorCode } from './errors';
export { OFFICE_FONT_FALLBACKS, resolvePptxFontFamily } from './fonts';
export { parsePresentation, presentationParsingDefaults } from './parse';
export { createPptxThumbnailRenderer } from './thumbnail-renderer';
export { extractPresentationBlocks, initWasm, setWasmSource } from './wasm';
export type { WasmSource, WorkerWasmSource } from './wasm';
export {
  flattenPresentationBlocks,
  isPresentationFormat,
  PRESENTATION_FORMATS,
} from '@extend-ai/react-pptx-model';
export type {
  ExtractPresentationBlocksOptions,
  PptxSourceRef,
  PresentationBlock,
  PresentationWord,
  StructuredPresentation,
} from '@extend-ai/react-pptx-model';
export {
  normalizedPptxBoundingBox,
  resolvePptxBlockGeometries,
  resolvePptxSourceGeometry,
  resolvePptxWordGeometries,
  revealPptxSource,
} from './block-geometry';
export type {
  PptxBlockFragment,
  PptxBlockGeometry,
  PptxBoundingBox,
  PptxHighlightTarget,
} from './block-geometry';
export type * from './vanilla-types';
export type {
  BinaryPresentationSource,
  CommentAnchor,
  CommentMoniker,
  CommentTask,
  ModernComment,
  ParsePresentationOptions,
  ParsedPresentation,
  PicturePaintBounds,
  PptxFontOptions,
  PptxFontSource,
  PptxPerformanceMeasurement,
  PptxPerformancePhase,
  PptxSlideThumbnailRenderOptions,
  PptxThumbnailOutput,
  PptxThumbnailRenderOptions,
  PptxThumbnailRenderResult,
  PptxThumbnailRenderer,
  PptxThumbnailRendererOptions,
  PptxViewerController,
  PresentationAsset,
  PresentationDocument,
  PresentationEmbeddedFont,
  PresentationFormat,
  PresentationMetadata,
  PresentationSearchResult,
  PresentationSlide,
  PresentationSource,
  PresentationTheme,
  PresentationWarning,
  SearchHighlightOptions,
  Slide,
  SlideComment,
  SlideLayout,
  SlideMaster,
  SlideNode,
  SlideNote,
  ThumbnailRenderContext,
  ViewerMode,
  ViewerSearchOptions,
  ViewerZoomLevel,
  ViewerZoomMode,
  ViewerZoomState,
  VirtualizationOptions,
} from './types';

function DomContent({ node }: { node: Node }) {
  const hostRef = React.useRef<HTMLSpanElement>(null);

  React.useLayoutEffect(() => {
    const host = hostRef.current;
    if (!host) return;
    host.replaceChildren(node);
    return () => {
      if (node.parentNode === host) host.removeChild(node);
    };
  }, [node]);

  return <span ref={hostRef} style={{ display: 'contents' }} />;
}

function toReactContent(content: PptxVanillaContent): React.ReactNode {
  // The viewer falls back to its default for null, so an explicit null from
  // the host has to stay a rendered (empty) value.
  if (content === null) return <></>;
  return typeof content === 'object' ? <DomContent node={content} /> : content;
}

const hasSource = (source: PresentationSource | null | undefined): source is PresentationSource =>
  source !== undefined && source !== null;

const isParsedPresentation = (source: unknown): source is ParsedPresentation =>
  typeof source === 'object' &&
  source !== null &&
  'kind' in source &&
  source.kind === 'parsed-presentation';

interface LoadState {
  error: PptxViewerError | null;
  presentation: ParsedPresentation | null;
  ready: boolean;
}

const INITIAL_LOAD_STATE: LoadState = { error: null, presentation: null, ready: false };

/** Controller published while no source is set. */
const IDLE_CONTROLLER: PptxViewerController = {
  goToSlide: async () => {},
  next: async () => {},
  previous: async () => {},
  setZoom: async () => {},
  setFitMode: async () => {},
  search: () => [],
  highlightSearchResult: async () => {},
  clearSearchHighlights: () => {},
  isReady: () => false,
  renderThumbnail: async () => {
    throw new Error('The PowerPoint viewer is not ready to render thumbnails.');
  },
  getDocument: () => null,
  getSlideIndex: () => 0,
  getZoom: () => 'automatic',
  getResolvedZoom: () => 100,
};

/** Detaches the controller's methods from `this` so they survive destructuring. */
function bindController(controller: PptxViewerController): PptxViewerController {
  return {
    goToSlide: (index, scrollOptions) => controller.goToSlide(index, scrollOptions),
    next: () => controller.next(),
    previous: () => controller.previous(),
    setZoom: (level) => controller.setZoom(level),
    setFitMode: (mode) => controller.setFitMode(mode),
    search: (query, options) => controller.search(query, options),
    highlightSearchResult: (result, options) => controller.highlightSearchResult(result, options),
    clearSearchHighlights: () => controller.clearSearchHighlights(),
    isReady: () => controller.isReady(),
    renderThumbnail: (index, target, options) => controller.renderThumbnail(index, target, options),
    getDocument: () => controller.getDocument(),
    getSlideIndex: () => controller.getSlideIndex(),
    getZoom: () => controller.getZoom(),
    getResolvedZoom: () => controller.getResolvedZoom(),
  };
}

function VanillaViewerRoot({
  generation,
  options,
  publish,
}: {
  generation: number;
  options: PptxVanillaViewerOptions;
  publish: (controller: PptxVanillaViewerController, generation: number) => void;
}) {
  const sourceSet = hasSource(options.source);
  const [inner, setInner] = React.useState<PptxViewerController | null>(null);
  const [load, setLoad] = React.useState(INITIAL_LOAD_STATE);
  // Slide and zoom live inside the viewer; a revision republishes the
  // controller so subscribers can read their new values.
  const [revision, bumpRevision] = React.useReducer((value: number) => value + 1, 0);
  const latestOptions = React.useRef(options);
  latestOptions.current = options;

  const handlers = React.useMemo(
    () => ({
      onLoad(presentation: ParsedPresentation) {
        setLoad({ error: null, presentation, ready: false });
        latestOptions.current.onLoad?.(presentation);
      },
      onReady(controller: PptxViewerController) {
        setLoad((current) => ({ ...current, ready: true }));
        latestOptions.current.onReady?.(controller);
      },
      onError(error: PptxViewerError) {
        setLoad((current) => ({ ...current, error, ready: false }));
        latestOptions.current.onError?.(error);
      },
      onSlideChange(index: number) {
        bumpRevision();
        latestOptions.current.onSlideChange?.(index);
      },
      onZoomChange(state: ViewerZoomState) {
        bumpRevision();
        latestOptions.current.onZoomChange?.(state);
      },
    }),
    [],
  );

  const controller = React.useMemo<PptxVanillaViewerController>(
    () => ({
      ...(sourceSet && inner ? bindController(inner) : IDLE_CONTROLLER),
      isLoading: sourceSet && !load.error && !load.ready,
      error: load.error,
      hasPresentation: sourceSet && load.ready && !load.error && load.presentation !== null,
    }),
    [sourceSet, inner, load, revision],
  );

  React.useLayoutEffect(() => publish(controller, generation), [controller, generation, publish]);

  const {
    source,
    emptyState,
    loadingState,
    errorState,
    renderThumbnail,
    onLoad: _onLoad,
    onReady: _onReady,
    onError: _onError,
    onSlideChange: _onSlideChange,
    onZoomChange: _onZoomChange,
    ...viewerOptions
  } = options;

  if (!hasSource(source)) {
    const { className, style, width, height } = viewerOptions;
    return (
      <div
        className={['rpv-root', className].filter(Boolean).join(' ')}
        style={
          {
            ...viewerShellStyle(height),
            ...(width !== undefined ? { width } : {}),
            ...style,
          } as React.CSSProperties
        }
      >
        <div className="rpv-workspace">
          <main className="rpv-stage">
            <div className="rpv-status">
              {emptyState === undefined ? 'No presentation loaded.' : toReactContent(emptyState)}
            </div>
          </main>
        </div>
      </div>
    );
  }

  const viewerProps = {
    ...viewerOptions,
    ...handlers,
    source,
    ...(emptyState !== undefined ? { emptyState: toReactContent(emptyState) } : {}),
    ...(loadingState !== undefined ? { renderLoading: () => toReactContent(loadingState) } : {}),
    ...(errorState !== undefined
      ? {
          renderError: (error: PptxViewerError) =>
            toReactContent(typeof errorState === 'function' ? errorState(error) : errorState),
        }
      : {}),
    ...(renderThumbnail
      ? {
          renderThumbnail: (context: Parameters<typeof renderThumbnail>[0]) =>
            toReactContent(renderThumbnail(context)),
        }
      : {}),
  } as ReactPptxViewerProps;

  return <ReactPptxViewer {...viewerProps} ref={setInner} />;
}

function mergeOptions(
  current: PptxVanillaViewerOptions,
  next: PptxVanillaViewerOptionsUpdate,
): PptxVanillaViewerOptions {
  return { ...current, ...next } as PptxVanillaViewerOptions;
}

/**
 * A new source or new parse options start a fresh viewer. A parsed
 * presentation replacing another parsed presentation updates in place, which
 * keeps the scroll position when a host re-supplies an edited model.
 */
function startsFreshViewer(
  current: PptxVanillaViewerOptions,
  next: PptxVanillaViewerOptions,
): boolean {
  if (current.source !== next.source) {
    return !(isParsedPresentation(current.source) && isParsedPresentation(next.source));
  }
  return current.parseOptions !== next.parseOptions;
}

function createViewer(
  container: Element | DocumentFragment,
  initialOptions: PptxVanillaViewerOptions,
): PptxVanillaViewer {
  let options = mergeOptions({}, initialOptions);
  const element = container.ownerDocument.createElement('div');
  element.style.display = 'contents';
  container.appendChild(element);
  const root = createRoot(element);
  const listeners = new Set<(controller: PptxVanillaViewerController) => void>();
  let controller: PptxVanillaViewerController | null = null;
  let destroyed = false;
  let notificationPending = false;
  let generation = 0;

  const publish = (next: PptxVanillaViewerController, publishedGeneration: number) => {
    if (destroyed || publishedGeneration !== generation) return;
    controller = next;
    if (notificationPending) return;
    notificationPending = true;
    queueMicrotask(() => {
      notificationPending = false;
      if (destroyed || !controller) return;
      const current = controller;
      for (const listener of listeners) listener(current);
    });
  };

  const render = () =>
    root.render(
      <VanillaViewerRoot
        key={generation}
        generation={generation}
        options={options}
        publish={publish}
      />,
    );
  const assertActive = () => {
    if (destroyed) throw new Error('The viewer has been destroyed.');
  };

  render();

  return {
    element,
    getController: () => controller,
    reload() {
      assertActive();
      generation += 1;
      controller = null;
      render();
    },
    setOptions(next) {
      assertActive();
      const updated = mergeOptions(options, next);
      if (startsFreshViewer(options, updated)) {
        generation += 1;
        controller = null;
      }
      options = updated;
      render();
    },
    subscribe(listener) {
      assertActive();
      listeners.add(listener);
      if (controller) listener(controller);
      return () => {
        listeners.delete(listener);
      };
    },
    destroy() {
      if (destroyed) return;
      destroyed = true;
      listeners.clear();
      controller = null;
      root.unmount();
      element.remove();
    },
  };
}

export class PptxViewer implements PptxVanillaViewer {
  readonly element: HTMLElement;
  private readonly viewer: PptxVanillaViewer;

  constructor(container: Element | DocumentFragment, options: PptxVanillaViewerOptions = {}) {
    this.viewer = createViewer(container, options);
    this.element = this.viewer.element;
  }

  getController() {
    return this.viewer.getController();
  }
  setOptions(options: PptxVanillaViewerOptionsUpdate) {
    this.viewer.setOptions(options);
  }
  reload() {
    this.viewer.reload();
  }
  subscribe(listener: (controller: PptxVanillaViewerController) => void) {
    return this.viewer.subscribe(listener);
  }
  destroy() {
    this.viewer.destroy();
  }
}

/** Mounts a presentation viewer in `container` without React. */
export function createPptxViewer(
  container: Element | DocumentFragment,
  options: PptxVanillaViewerOptions = {},
): PptxViewer {
  return new PptxViewer(container, options);
}

/**
 * Draws block or word highlights over the slides mounted inside `root`, the
 * element that encloses one viewer. Highlights follow scrolling, resizing,
 * font loading, and zoom until `destroy()` is called.
 */
export function createPptxBlockHighlights(
  root: HTMLElement,
  initialOptions: PptxVanillaBlockHighlightsOptions = {},
): PptxVanillaBlockHighlights {
  // The host only anchors the renderer; highlights are portaled onto slides.
  // The marker attribute keeps the highlight observer from reacting to it.
  const host = root.ownerDocument.createElement('div');
  host.hidden = true;
  host.setAttribute('data-rpv-block-highlight', '');
  root.appendChild(host);
  const highlightRoot = createRoot(host);
  const rootRef = { current: root };
  let options = initialOptions;
  let destroyed = false;

  const render = () => {
    const props = { rootRef } as PptxBlockHighlightsProps & Record<string, unknown>;
    for (const [key, value] of Object.entries(options)) {
      if (value !== undefined && value !== null) props[key] = value;
    }
    highlightRoot.render(<PptxBlockHighlights {...props} />);
  };

  render();

  return {
    setOptions(next) {
      if (destroyed) throw new Error('The highlights have been destroyed.');
      options = { ...options, ...next } as PptxVanillaBlockHighlightsOptions;
      render();
    },
    destroy() {
      if (destroyed) return;
      destroyed = true;
      highlightRoot.unmount();
      host.remove();
    },
  };
}
