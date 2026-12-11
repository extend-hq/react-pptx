import type {
  PresentationDocument,
  SlideNode,
  TextParagraph,
  TextRun,
} from '@extend-ai/react-pptx-model';
import { planPptxOps, type PptxOp, type PptxChange } from './ops';
import { indexPptxBlocks } from './read';
import {
  completeNumber,
  completeString,
  partialField,
  readPartialJson,
  type PartialJson,
} from './partial-json';
import { streamingTextPrefix } from './stream-words';

function previewOp(value: PartialJson): PptxOp | undefined {
  const field = (key: string) => partialField(value, key);
  const op = completeString(field('op'));
  const block = completeString(field('block'));
  const content = field(op === 'replaceText' ? 'replace' : 'text');
  if (content?.type !== 'string') return;
  const text = content.complete ? content.value : streamingTextPrefix(content.value);
  if (!text && !content.complete) return;
  if (op === 'setText' && block) return { op, block, text };
  if (op === 'replaceText' && block) {
    const find = completeString(field('find'));
    const occurrence = completeNumber(field('occurrence'));
    if (find)
      return {
        op,
        block,
        find,
        replace: text,
        ...(occurrence === undefined ? {} : { occurrence }),
      };
  }
  if (op === 'addTextBox') {
    const slide = completeNumber(field('slide'));
    const bounds = field('bounds');
    const coord = (key: string) => completeNumber(partialField(bounds, key));
    const x = coord('x'),
      y = coord('y'),
      width = coord('width'),
      height = coord('height');
    if (slide && bounds?.complete && x !== undefined && y !== undefined && width && height)
      return { op, slide, text, bounds: { x, y, width, height } };
  }
}

export function previewChanges(
  model: PresentationDocument,
  revision: number,
  raw: string,
): PptxChange[] {
  try {
    const input = readPartialJson(raw);
    if (completeNumber(partialField(input, 'revision')) !== revision) return [];
    const ops = partialField(input, 'ops');
    if (ops?.type !== 'array' || ops.items.length > 100) return [];
    const ready = ops.items.map(previewOp).filter((op): op is PptxOp => !!op);
    return ready.length ? planPptxOps(model, ready).changes : [];
  } catch {
    return [];
  }
}

export function changedSpan(old: string, text: string) {
  let start = 0,
    end = old.length,
    to = text.length;
  while (start < end && start < to && old[start] === text[start]) start++;
  while (end > start && to > start && old[end - 1] === text[to - 1]) {
    end--;
    to--;
  }
  if (start && /[\uDC00-\uDFFF]/.test(text[start] ?? '')) start--;
  if (/[\uDC00-\uDFFF]/.test(text[to] ?? '')) {
    to++;
    end++;
  }
  return { start, end, to };
}

// Keep runs outside the changed span and inherit the style at the insertion point.
function previewRuns(runs: TextRun[], text: string): TextRun[] {
  const { start, end, to } = changedSpan(runs.map((run) => run.text).join(''), text);
  const before: TextRun[] = [],
    after: TextRun[] = [];
  let offset = 0,
    style: TextRun | undefined;
  for (const run of runs) {
    if (offset <= start && run.text !== '\n') style = run;
    if (offset < start) before.push({ ...run, text: run.text.slice(0, start - offset) });
    if (offset + run.text.length > end)
      after.push({ ...run, text: run.text.slice(Math.max(0, end - offset)) });
    offset += run.text.length;
  }
  if (to > start) before.push({ ...style, text: text.slice(start, to) });
  return [...before, ...after];
}

export function previewModel(
  model: PresentationDocument,
  changes: PptxChange[],
): PresentationDocument {
  const slides = model.slides.slice();
  const index = indexPptxBlocks(model);
  for (const change of changes) {
    const target = index.get(change.block)!;
    const i = target.block.slide - 1;
    const slide = slides[i]!;
    if (slide === model.slides[i]) slides[i] = { ...slide, nodes: slide.nodes.slice() };
    let nodes = slides[i]!.nodes;
    if (change.operation.op === 'addTextBox') {
      nodes.push({
        id: 'preview-' + nodes.length,
        type: 'shape',
        geometry: { preset: 'rect' },
        transform: change.operation.bounds,
        paragraphs: change.after.split('\n').map((text) => ({ runs: [{ text }] })),
      });
      continue;
    }
    const paragraph = target.paragraph;
    if (!paragraph || !target.path) continue;
    const replace = (paragraphs: TextParagraph[]) =>
      paragraphs.map((p, n) =>
        n === paragraph.index ? { ...p, runs: previewRuns(p.runs, change.after) } : p,
      );
    for (const j of target.path.split('.').map(Number)) {
      const node: SlideNode = nodes[j]!;
      if (node.type === 'group') {
        const children: SlideNode[] = node.children.slice();
        nodes[j] = { ...node, children };
        nodes = children;
      } else if (node.type === 'shape') {
        nodes[j] = { ...node, paragraphs: replace(node.paragraphs ?? []) };
      } else if (node.type === 'table') {
        nodes[j] = {
          ...node,
          rows: node.rows.map((row, r) =>
            r === paragraph.row
              ? row.map((cell, c) =>
                  c === paragraph.column ? { ...cell, paragraphs: replace(cell.paragraphs) } : cell,
                )
              : row,
          ),
        };
      }
    }
  }
  return { ...model, slides };
}
