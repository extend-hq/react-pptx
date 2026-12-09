import type { PresentationSearchResult, PresentationWarning } from '@extend-ai/react-pptx-model';
import type { PptxBlockGeometry, PptxHighlightTarget } from './block-geometry';
import type { PptxViewerError } from './errors';
import type {
  ParsePresentationOptions,
  ParsedPresentation,
  PptxFontOptions,
  PptxPerformanceMeasurement,
  PptxViewerController,
  PresentationSource,
  SearchHighlightOptions,
  ThumbnailRenderContext,
  ViewerMode,
  ViewerSearchOptions,
  ViewerZoomLevel,
  ViewerZoomState,
  VirtualizationOptions,
} from './types';

/** Text or a DOM node. `null` renders nothing. */
export type PptxVanillaContent = Node | string | number | null;

/** Inline styles keyed by camelCase property or `--custom-property`. */
export type PptxVanillaStyle = Readonly<Record<string, string | number | undefined>>;

export interface PptxVanillaViewerOptions {
  /**
   * URL, bytes, `Blob`/`File`, or an already parsed presentation. Omit or pass
   * `null` to show `emptyState` until a presentation is chosen.
   */
  source?: PresentationSource | null;
  mode?: ViewerMode;
  /** Zero-based slide shown first. Navigate afterwards through the controller. */
  initialSlide?: number;
  /** Initial zoom percentage or responsive mode. Change it through the controller. */
  defaultZoom?: ViewerZoomLevel;
  width?: number;
  height?: number | string;
  showToolbar?: boolean;
  showThumbnails?: boolean;
  showNotes?: boolean;
  showDiagnostics?: boolean;
  showSlideLabels?: boolean;
  virtualization?: boolean | VirtualizationOptions;
  /** Font loading, substitution, and missing-font diagnostics. */
  fonts?: PptxFontOptions;
  parseOptions?: ParsePresentationOptions;
  searchQuery?: string | RegExp;
  searchOptions?: ViewerSearchOptions;
  activeSearchResult?: number | PresentationSearchResult | null;
  searchHighlightOptions?: SearchHighlightOptions;
  className?: string;
  style?: PptxVanillaStyle;
  toolbarClassName?: string;
  viewportClassName?: string;
  toolbarStyle?: PptxVanillaStyle;
  viewportStyle?: PptxVanillaStyle;
  /** Shown when no source is set or the presentation has no slides. */
  emptyState?: PptxVanillaContent;
  loadingState?: PptxVanillaContent;
  errorState?: PptxVanillaContent | ((error: PptxViewerError) => PptxVanillaContent);
  renderThumbnail?: (context: ThumbnailRenderContext) => PptxVanillaContent;
  onReady?: (controller: PptxViewerController) => void;
  onLoad?: (presentation: ParsedPresentation) => void;
  onError?: (error: PptxViewerError) => void;
  onWarning?: (warning: PresentationWarning) => void;
  onSlideChange?: (index: number) => void;
  /** Reports semantic zoom changes and responsive percentage recalculation. */
  onZoomChange?: (state: ViewerZoomState) => void;
  onSlideRendered?: (index: number, element: HTMLElement) => void;
  onSlideUnmounted?: (index: number) => void;
  onSearchResults?: (results: readonly PresentationSearchResult[]) => void;
  onThumbnailRendered?: (index: number, element: HTMLElement) => void;
  /** Receives parsing, font preparation, and rendering timings. */
  onPerformanceMeasurement?: (measurement: PptxPerformanceMeasurement) => void;
  /** Supplies the internal slide surface to host integrations and test harnesses. */
  onViewportReady?: (element: HTMLDivElement) => void;
}

/** Options accepted by `setOptions`; an explicit `undefined` clears an option. */
export type PptxVanillaViewerOptionsUpdate = {
  [Key in keyof PptxVanillaViewerOptions]?: PptxVanillaViewerOptions[Key] | undefined;
};

export interface PptxVanillaViewerController extends PptxViewerController {
  /** True while the source is being fetched, parsed, or rendered for the first time. */
  isLoading: boolean;
  error: PptxViewerError | null;
  /** True once the presentation is parsed and its slide renderer is ready. */
  hasPresentation: boolean;
}

export interface PptxVanillaViewer {
  /** Element created inside the container. It uses `display: contents`. */
  readonly element: HTMLElement;
  /** Latest controller, or `null` before the first render and after `destroy()`. */
  getController(): PptxVanillaViewerController | null;
  /** Discards the current viewer state and loads the configured source again. */
  reload(): void;
  setOptions(options: PptxVanillaViewerOptionsUpdate): void;
  /** Reports controller updates. Returns an unsubscribe function. */
  subscribe(listener: (controller: PptxVanillaViewerController) => void): () => void;
  destroy(): void;
}

export interface PptxVanillaBlockHighlightsOptions {
  /** Active block or word, drawn with a heavier outline. */
  block?: PptxHighlightTarget | null;
  blocks?: readonly PptxHighlightTarget[];
  color?: string;
  colorForBlock?: (block: PptxHighlightTarget) => string;
  /** Geometry of the active `block`. */
  onGeometry?: (geometry: PptxBlockGeometry) => void;
  /** Geometry of every supplied target, keyed by block or word ID. */
  onGeometries?: (geometry: Map<string, PptxBlockGeometry>) => void;
}

export interface PptxVanillaBlockHighlights {
  setOptions(options: {
    [Key in keyof PptxVanillaBlockHighlightsOptions]?:
      PptxVanillaBlockHighlightsOptions[Key] | undefined;
  }): void;
  destroy(): void;
}
