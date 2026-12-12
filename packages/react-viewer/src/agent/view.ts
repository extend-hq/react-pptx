import type { PresentationDocument } from '@extend-ai/react-pptx-model';
import { indexPptxBlocks, type PptxTarget } from './read';
import { locateQuote, type PptxBlockTarget } from './ops';
import type { PptxViewContext } from './session';

export function pptxTargetElement(root: HTMLElement, target: PptxTarget) {
  const surface = root.querySelector<HTMLElement>(
    '[data-rpv-slide-index="' + (target.block.slide - 1) + '"]',
  );
  if (!surface || target.path === undefined) return surface;
  const node = surface.querySelector<HTMLElement>('[data-rpv-node-path="' + target.path + '"]');
  const p = target.paragraph;
  if (!node || !p) return node;
  const cell =
    p.row === undefined
      ? node
      : node.querySelector<HTMLElement>(
          '[data-rpv-cell-row="' + p.row + '"][data-rpv-cell-column="' + p.column + '"]',
        );
  return cell?.querySelector<HTMLElement>('[data-rpv-text-paragraph="' + p.index + '"]') ?? null;
}

function spans(element: HTMLElement) {
  return Array.from(element.querySelectorAll<HTMLElement>('[data-rpv-source-start]')).filter(
    (s) => s.textContent === s.dataset.rpvSourceText,
  );
}
export function pptxTextRange(element: HTMLElement, start: number, end: number) {
  const doc = element.ownerDocument;
  const range = doc.createRange();
  let began = false;
  for (const span of spans(element)) {
    let offset = Number(span.dataset.rpvSourceStart);
    const walker = doc.createTreeWalker(span, NodeFilter.SHOW_TEXT);
    while (walker.nextNode()) {
      const text = walker.currentNode as Text;
      const next = offset + text.length;
      if (!began && start >= offset && start < next) {
        range.setStart(text, start - offset);
        began = true;
      }
      if (began && end <= next && end >= offset) {
        range.setEnd(text, end - offset);
        return range;
      }
      offset = next;
    }
  }
  return undefined;
}

function selectedText(
  element: HTMLElement,
  selection: Range,
  target: PptxTarget,
): PptxBlockTarget | undefined {
  let start = Infinity,
    end = 0;
  for (const span of spans(element)) {
    if (!selection.intersectsNode(span)) continue;
    const from = Number(span.dataset.rpvSourceStart);
    const offset = (node: Node, at: number, fallback: number) => {
      if (!span.contains(node)) return fallback;
      const range = element.ownerDocument.createRange();
      range.selectNodeContents(span);
      range.setEnd(node, at);
      return from + range.toString().length;
    };
    start = Math.min(start, offset(selection.startContainer, selection.startOffset, from));
    end = Math.max(
      end,
      offset(selection.endContainer, selection.endOffset, Number(span.dataset.rpvSourceEnd)),
    );
  }
  const text = target.block.text;
  if (start >= end || element.dataset.rpvSourceText !== text) return;
  const find = text.slice(start, Math.min(start + 2000, end));
  if (!find) return;
  const occurrence = text.slice(0, start).split(find).length;
  return { block: target.block.id, find, occurrence };
}

export function getPptxViewContext(
  root: HTMLElement,
  model: PresentationDocument,
  slide: number,
  selectedObject?: string,
): PptxViewContext {
  const index = indexPptxBlocks(model);
  const visibleBlocks: string[] = [];
  const selection: PptxBlockTarget[] = [];
  const view = root.getBoundingClientRect();
  const browser = root.ownerDocument.getSelection();
  const range =
    browser?.rangeCount && !browser.isCollapsed && root.contains(browser.anchorNode)
      ? browser.getRangeAt(0)
      : undefined;
  const intersects = (element: HTMLElement) => {
    const box = element.getBoundingClientRect();
    return (
      box.right > view.left &&
      box.left < view.right &&
      box.bottom > view.top &&
      box.top < view.bottom
    );
  };
  const mounted = new Set(
    Array.from(root.querySelectorAll<HTMLElement>('[data-rpv-slide-index]'))
      .filter(intersects)
      .map((el) => Number(el.dataset.rpvSlideIndex) + 1),
  );
  for (const target of index.values()) {
    if (!mounted.has(target.block.slide) || target.block.kind === 'note') continue;
    if (visibleBlocks.length >= 100 && (!range || selection.length >= 20)) break;
    const el = pptxTargetElement(root, target);
    if (!el) continue;
    if (visibleBlocks.length < 100 && intersects(el)) visibleBlocks.push(target.block.id);
    if (range && target.paragraph && selection.length < 20 && range.intersectsNode(el)) {
      const hit = selectedText(el, range, target);
      if (hit) selection.push(hit);
    }
  }
  if (!selection.length && selectedObject && index.has(selectedObject))
    selection.push({ block: selectedObject });
  return { slide, visibleBlocks, selection };
}

export function revealPptxTarget(
  root: HTMLElement,
  model: PresentationDocument,
  target: PptxBlockTarget,
  select = false,
) {
  const hit = indexPptxBlocks(model).get(target.block);
  if (!hit) return false;
  const el = pptxTargetElement(root, hit);
  if (!el) return false;
  let range: Range | undefined;
  if (target.find !== undefined) {
    if (!hit.paragraph) return false;
    try {
      const span = locateQuote(hit.block.text, target.find, target.occurrence);
      range = pptxTextRange(el, span.start, span.end);
      if (!range || range.toString() !== target.find) return false;
    } catch {
      return false;
    }
  }
  el.scrollIntoView?.({ block: 'nearest', inline: 'nearest' });
  if (select) {
    const selection = root.ownerDocument.getSelection();
    if (!selection) return false;
    if (!range) {
      range = root.ownerDocument.createRange();
      range.selectNodeContents(el);
    }
    selection.removeAllRanges();
    selection.addRange(range);
  } else if (range && globalThis.CSS?.highlights) {
    const marker = new Highlight(range);
    CSS.highlights.set('rpv-quote', marker);
    setTimeout(() => {
      if (CSS.highlights.get('rpv-quote') === marker) CSS.highlights.delete('rpv-quote');
    }, 1400);
  } else if (!globalThis.matchMedia?.('(prefers-reduced-motion: reduce)').matches) {
    el.animate?.([{ outline: '3px solid var(--brand)' }, { outline: '3px solid transparent' }], {
      duration: 1200,
    });
  }
  return true;
}
