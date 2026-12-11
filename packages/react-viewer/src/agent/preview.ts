import type {
  PresentationDocument,
  SlideNode,
  TextParagraph,
  TextRun,
} from '@extend-ai/react-pptx-model';
import { shapePresets, planPptxOps, type PptxOp, type PptxChange } from './ops';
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
  const after = completeString(field('after')),
    before = completeString(field('before'));
  const block =
    completeString(field('block')) ?? (op === 'insertParagraphs' ? (after ?? before) : undefined);
  if (op === 'insertParagraphs' && block) {
    const position =
      completeString(field('position')) ?? (after ? 'after' : before ? 'before' : undefined);
    const list = field('paragraphs');
    if (list?.type !== 'array' || (position !== 'before' && position !== 'after')) return;
    const paragraphs = list.items.flatMap((item) => {
      const p = item.type === 'object' ? partialField(item, 'text') : item;
      return p?.type === 'string' ? [p.complete ? p.value : streamingTextPrefix(p.value)] : [];
    });
    if (paragraphs.length) return { op, block, position, paragraphs };
    return;
  }
  const content = field(op === 'replaceText' ? 'replace' : 'text');
  if (content?.type !== 'string') return;
  const text = content.complete ? content.value : streamingTextPrefix(content.value);
  if (!text && !content.complete) return;
  if (op === 'setText' && block) return { op, block, text };
  if (op === 'insertAtOffset' && block) {
    const offset = completeNumber(field('offset')),
      expectedText = completeString(field('expectedText'));
    if (offset !== undefined && expectedText !== undefined)
      return { op, block, offset, expectedText, text };
  }
  if (op === 'setSpeakerNotes') {
    const slide = completeNumber(field('slide'));
    if (slide) return { op, slide, text };
  }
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
  if (op === 'addTextBox' || op === 'addShape') {
    const slide = completeNumber(field('slide'));
    const bounds = field('bounds');
    const coord = (key: string) => completeNumber(partialField(bounds, key));
    const x = coord('x'),
      y = coord('y'),
      width = coord('width'),
      height = coord('height');
    if (slide && bounds?.complete && x !== undefined && y !== undefined && width && height) {
      if (op === 'addShape') {
        const preset = shapePresets.find((p) => p === completeString(field('preset')));
        const fill = completeString(field('fill'));
        if (!preset || !text) return;
        return {
          op,
          slide,
          text,
          preset,
          ...(fill ? { fill } : {}),
          bounds: { x, y, width, height },
        };
      }
      return { op, slide, text, bounds: { x, y, width, height } };
    }
  }
}

export function previewChanges(
  model: PresentationDocument,
  revision: number,
  raw: string,
  observed = revision,
  allowed?: ReadonlySet<PptxOp['op']>,
): PptxChange[] {
  try {
    const input = readPartialJson(raw);
    const pin = partialField(input, 'revision');
    if ((pin && pin.type !== 'null' ? completeNumber(pin) : observed) !== revision) return [];
    const ops = partialField(input, 'ops');
    if (ops?.type !== 'array' || ops.items.length > 100) return [];
    if (
      allowed &&
      ops.items.some((item) => {
        const name = completeString(partialField(item, 'op'));
        return name && !allowed.has(name as PptxOp['op']);
      })
    )
      return [];
    const ready = ops.items.map(previewOp).filter((op): op is PptxOp => !!op);
    if (!ready.length) return [];
    const { changes } = planPptxOps(model, ready);
    for (const c of changes) {
      if (c.operation.op === 'insertParagraphs') c.block = c.operation.block;
      if (c.operation.op === 'setSpeakerNotes') c.block = c.block.split('/')[0]!;
    }
    return changes;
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
    const op = change.operation;
    if (op.op === 'setSpeakerNotes') {
      slides[i]!.notes = [
        {
          text: change.after,
          paragraphs: change.after.split('\n').map((text) => ({ runs: [{ text }] })),
        },
      ];
      continue;
    }
    if (op.op === 'addTextBox' || op.op === 'addShape') {
      const fill = op.op === 'addShape' ? (op.fill ?? '4472C4') : 'none';
      nodes.push({
        id: 'preview-' + nodes.length,
        type: 'shape',
        geometry: { preset: op.op === 'addShape' ? op.preset : 'rect' },
        fill:
          fill === 'none'
            ? { type: 'none' }
            : { type: 'solid', color: { value: '#' + fill.replace(/^#/, '') } },
        transform: op.bounds,
        paragraphs: change.after.split('\n').map((text) => ({ runs: [{ text }] })),
      });
      continue;
    }
    const paragraph = target.paragraph;
    if (!paragraph || !target.path) continue;
    const replace = (paragraphs: TextParagraph[]) => {
      if (op.op === 'insertParagraphs') {
        const copy = paragraphs.slice();
        copy.splice(
          paragraph.index + (op.position === 'before' ? 0 : 1),
          0,
          ...change.after.split('\n').map((text) => ({ runs: [{ text }] })),
        );
        return copy;
      }
      return paragraphs.map((p, n) =>
        n === paragraph.index ? { ...p, runs: previewRuns(p.runs, change.after) } : p,
      );
    };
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
