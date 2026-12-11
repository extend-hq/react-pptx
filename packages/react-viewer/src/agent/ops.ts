import type { PresentationDocument, Rect } from '@extend-ai/react-pptx-model';
import { indexPptxBlocks, pptxSlideId } from './read';
import type { SlidePatch } from './package-edit';

export type PptxOp =
  | { op: 'setText'; block: string; text: string }
  | { op: 'replaceText'; block: string; find: string; replace: string; occurrence?: number }
  | { op: 'setBounds'; block: string; bounds: Rect }
  | { op: 'addSlide'; layoutFrom?: number }
  | { op: 'moveSlide'; slide: number; to: number }
  | { op: 'addTextBox'; slide: number; bounds: Rect; text: string };

export interface PptxChange {
  operation: PptxOp;
  block: string;
  change: 'created' | 'changed';
  label: string;
  before: string;
  after: string;
}
export interface PptxApplyResult {
  revision: number;
  changes: PptxChange[];
}

const coordKeys = ['x', 'y', 'width', 'height'] as const;
function validBounds(value: Rect) {
  if (
    !value ||
    !coordKeys.every((k) => Number.isSafeInteger(value[k])) ||
    value.width <= 0 ||
    value.height <= 0
  )
    throw new Error('Bounds require integer EMUs and a positive width and height.');
}
function textValue(value: unknown): string {
  if (typeof value !== 'string' || /[\u0000-\u0008\u000b\u000c\u000e-\u001f]/.test(value))
    throw new Error('Expected valid slide text.');
  return value.replace(/\r\n?/g, '\n');
}
const formatBounds = (r: Rect) => coordKeys.map((k) => r[k]).join(', ');

export function planPptxOps(model: PresentationDocument, ops: readonly PptxOp[]) {
  if (model.format !== 'pptx') throw new Error('This presentation format is read only.');
  if (!Array.isArray(ops) || !ops.length || ops.length > 100)
    throw new Error('Supply a batch of 1 to 100 edits.');
  const index = indexPptxBlocks(model);
  const patches: SlidePatch[] = [];
  const changes: PptxChange[] = [];
  const texts = new Map<string, string>();
  const bounds = new Map<string, Rect>();
  for (const op of ops as readonly PptxOp[]) {
    if (!op || typeof op !== 'object') throw new Error('Invalid edit.');
    if (op.op === 'moveSlide' || op.op === 'addSlide') {
      if (ops.length !== 1)
        throw new Error('Send slide order changes individually, then read the new slide order.');
      const validSlide = (i: number) => Number.isInteger(i) && i >= 1 && i <= model.slides.length;
      if (op.op === 'moveSlide') {
        if (!validSlide(op.slide) || !validSlide(op.to))
          throw new Error('Slide number out of range.');
        if (op.slide === op.to) continue;
        patches.push({ order: 'move', slide: op.slide, to: op.to });
        changes.push({
          operation: op,
          block: pptxSlideId(model.slides[op.slide - 1]!),
          change: 'changed',
          label: 'Move slide',
          before: 'Slide ' + op.slide,
          after: 'Slide ' + op.to,
        });
      } else {
        const from = op.layoutFrom ?? model.slides.length;
        const layoutFrom = validSlide(from) && model.slides[from - 1]?.sourcePart;
        if (!layoutFrom) throw new Error('Choose an existing slide to inherit its layout.');
        patches.push({ order: 'append', layoutFrom });
        changes.push({
          operation: op,
          block: '',
          change: 'created',
          label: 'Add slide',
          before: '',
          after: 'Slide ' + (model.slides.length + 1),
        });
      }
      continue;
    }
    if (op.op === 'addTextBox') {
      const slide = Number.isInteger(op.slide) && model.slides[op.slide - 1];
      if (!slide || !slide.sourcePart) throw new Error('Slide not found.');
      validBounds(op.bounds);
      const text = textValue(op.text);
      patches.push({ part: slide.sourcePart, addTextBox: { bounds: op.bounds, text } });
      changes.push({
        operation: op,
        block: pptxSlideId(slide),
        change: 'created',
        label: 'Add text box on slide ' + op.slide,
        before: '',
        after: text,
      });
      continue;
    }
    const entry = index.get(op.block);
    if (!entry?.node || !entry.block.editable)
      throw new Error('Unknown or read-only target. Read the slide again.');
    const { node, block, paragraph } = entry;
    let before: string, after: string;
    if (op.op === 'setBounds') {
      if (!block.bounds || paragraph) throw new Error('Choose an object for setBounds.');
      validBounds(op.bounds);
      const previous = bounds.get(block.id) ?? block.bounds;
      before = formatBounds(previous);
      after = formatBounds(op.bounds);
      if (before === after) continue;
      patches.push({
        node: { ...node, transform: { ...node.transform, ...previous } },
        bounds: op.bounds,
      });
      bounds.set(block.id, op.bounds);
    } else if (op.op === 'setText' || op.op === 'replaceText') {
      if (!paragraph) throw new Error('Choose a paragraph for a text edit.');
      before = texts.get(block.id) ?? block.text;
      if (op.op === 'setText') after = textValue(op.text);
      else {
        const find = textValue(op.find);
        if (!find) throw new Error('Quote some existing text.');
        const occurrence = op.occurrence ?? 1;
        if (!Number.isSafeInteger(occurrence) || occurrence < 1)
          throw new Error('Occurrence starts at one.');
        let start = -find.length;
        for (let i = 0; i < occurrence; i++) {
          start = before.indexOf(find, start + find.length);
          if (start < 0) throw new Error('Quoted text not found. Read the slide again.');
        }
        if (op.occurrence === undefined && before.includes(find, start + find.length))
          throw new Error('The quote repeats. Specify occurrence.');
        after = before.slice(0, start) + textValue(op.replace) + before.slice(start + find.length);
      }
      if (before === after) continue;
      patches.push({ node, paragraph: { ...paragraph, text: after, expectedText: before } });
      texts.set(block.id, after);
    } else throw new Error('Unknown edit operation.');
    changes.push({
      operation: op,
      block: block.id,
      change: 'changed',
      label: 'Slide ' + block.slide + ' · ' + (node.name || node.type),
      before,
      after,
    });
  }
  return { patches, changes };
}
