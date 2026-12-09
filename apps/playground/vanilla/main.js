import {
  createPptxBlockHighlights,
  createPptxViewer,
  extractPresentationBlocks,
  flattenPresentationBlocks,
} from '@extend-ai/react-pptx/vanilla';
import '@extend-ai/react-pptx/styles.css';

const byId = (id) => document.getElementById(id);
const container = byId('viewer');
const fileInput = byId('file-input');
const sampleSelect = byId('sample');
const searchInput = byId('search');
const highlightInput = byId('highlights');
const INITIAL_SAMPLE = '/samples/generative-ai.pptx';

const emptyState = document.createElement('div');
emptyState.className = 'empty';
emptyState.innerHTML =
  '<strong>No presentation open</strong><span>Open a file or pick a sample to preview it.</span>';

let searchResults = [];
let highlights = null;
let highlightedDocument = null;

const viewer = createPptxViewer(container, {
  source: INITIAL_SAMPLE,
  height: '100%',
  emptyState,
  onSearchResults: (results) => {
    searchResults = results;
    renderSearchCount();
  },
  onError: (error) => console.error(error),
});
sampleSelect.value = INITIAL_SAMPLE;
byId('file-name').textContent = fileNameOf(INITIAL_SAMPLE);

function fileNameOf(source) {
  return typeof source === 'string' ? source.split('/').pop() : source.name;
}

function open(source) {
  clearSearch();
  viewer.setOptions({ source });
  byId('file-name').textContent = source ? fileNameOf(source) : 'No presentation';
  byId('close-file').disabled = !source;
}

/* --------------------------------- Files --------------------------------- */

byId('open-file').addEventListener('click', () => fileInput.click());
byId('close-file').addEventListener('click', () => {
  sampleSelect.value = '';
  open(null);
});
byId('close-file').disabled = false;
fileInput.addEventListener('change', () => {
  const file = fileInput.files?.[0];
  if (!file) return;
  sampleSelect.value = '';
  open(file);
  fileInput.value = '';
});
sampleSelect.addEventListener('change', () => {
  if (sampleSelect.value) open(sampleSelect.value);
});

/* ------------------------------ Navigation ------------------------------- */

byId('previous').addEventListener('click', () => void viewer.getController()?.previous());
byId('next').addEventListener('click', () => void viewer.getController()?.next());

const zoomBy = (delta) => {
  const controller = viewer.getController();
  if (controller) void controller.setZoom(Math.round(controller.getResolvedZoom()) + delta);
};
byId('zoom-out').addEventListener('click', () => zoomBy(-10));
byId('zoom-in').addEventListener('click', () => zoomBy(10));
byId('zoom-fit').addEventListener('click', () => void viewer.getController()?.setZoom('automatic'));

/* -------------------------------- Options -------------------------------- */

byId('single-slide').addEventListener('change', (event) => {
  viewer.setOptions({ mode: event.currentTarget.checked ? 'slide' : 'continuous' });
});
byId('thumbnails').addEventListener('change', (event) => {
  viewer.setOptions({ showThumbnails: event.currentTarget.checked });
});
byId('notes').addEventListener('change', (event) => {
  viewer.setOptions({ showNotes: event.currentTarget.checked });
});

/* -------------------------------- Search --------------------------------- */

function renderSearchCount() {
  byId('search-count').textContent = searchInput.value
    ? `${searchResults.length} ${searchResults.length === 1 ? 'match' : 'matches'}`
    : '';
}

function clearSearch() {
  searchInput.value = '';
  searchResults = [];
  viewer.setOptions({ searchQuery: undefined, activeSearchResult: undefined });
  renderSearchCount();
}

let searchTimer = 0;
searchInput.addEventListener('input', () => {
  clearTimeout(searchTimer);
  searchTimer = window.setTimeout(() => {
    const query = searchInput.value.trim();
    viewer.setOptions({
      searchQuery: query || undefined,
      activeSearchResult: query ? 0 : undefined,
    });
    if (!query) searchResults = [];
    renderSearchCount();
  }, 150);
});

/* ------------------------------ Highlights ------------------------------- */

async function syncHighlights(controller) {
  const deck =
    highlightInput.checked && controller.hasPresentation ? controller.getDocument() : null;
  if (deck === highlightedDocument) return;
  highlightedDocument = deck;
  highlights?.destroy();
  highlights = null;
  if (!deck) return;

  const structured = await extractPresentationBlocks(deck);
  if (highlightedDocument !== deck) return;
  const blocks = flattenPresentationBlocks(structured.blocks).filter(
    (block) => block.type === 'text',
  );
  highlights = createPptxBlockHighlights(container, { blocks, color: '#c43e1c' });
}

highlightInput.addEventListener('change', () => {
  const controller = viewer.getController();
  if (controller) void syncHighlights(controller);
});

/* --------------------------------- State --------------------------------- */

viewer.subscribe((controller) => {
  const deck = controller.getDocument();
  const slideCount = deck?.slides.length ?? 0;
  const slideIndex = controller.getSlideIndex();
  const ready = controller.hasPresentation;

  for (const element of document.querySelectorAll('[data-needs-deck]')) {
    element.disabled = !ready;
  }
  if (ready) {
    byId('previous').disabled = slideIndex <= 0;
    byId('next').disabled = slideIndex >= slideCount - 1;
  }
  byId('slide-count').textContent = ready ? `${slideIndex + 1} / ${slideCount}` : '– / –';
  byId('zoom-value').textContent = ready ? `${Math.round(controller.getResolvedZoom())}%` : '–';
  byId('zoom-fit').setAttribute('aria-pressed', String(controller.getZoom() === 'automatic'));

  byId('status').textContent = controller.isLoading
    ? 'Opening presentation…'
    : controller.error
      ? controller.error.message
      : ready
        ? `${deck.format.toUpperCase()} · ${slideCount} ${slideCount === 1 ? 'slide' : 'slides'}`
        : 'Ready';

  void syncHighlights(controller);
});
