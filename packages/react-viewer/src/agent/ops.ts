import { isNative, planNative, type PptxNativeOp } from './native-ops';
import type { PresentationDocument, Rect, TextParagraph } from '@extend-ai/react-pptx-model';
import { indexPptxBlocks, pptxSlideId, type PptxTarget } from './read';
import type { SlidePatch } from './package-edit';

export const shapePresets = [
  'rect',
  'roundRect',
  'ellipse',
  'triangle',
  'diamond',
  'rightArrow',
  'leftArrow',
  'chevron',
  'star5',
  'hexagon',
] as const;
export const objectAlignments = ['left', 'center', 'right', 'top', 'middle', 'bottom'] as const;
export interface PptxTextStyle {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string;
  highlight?: string;
  fontFamily?: string;
  fontSizePt?: number;
}
export interface PptxParagraphStyle {
  align?: 'left' | 'center' | 'right' | 'justify' | 'distributed';
  bullet?: boolean;
  level?: number;
}
export interface PptxBlockTarget {
  block: string;
  find?: string;
  occurrence?: number;
}
export interface PptxNewParagraph {
  text: string;
  align?: PptxParagraphStyle['align'];
}
type PlannedOp =
  | { op: 'splitParagraph'; block: string; find: string; occurrence?: number }
  | { op: 'joinParagraphs'; block: string; next: string; text?: string }
  | PptxNativeOp
  | { op: 'setText'; block: string; text: string }
  | { op: 'replaceText'; block: string; find: string; replace: string; occurrence?: number }
  | { op: 'insertAtOffset'; block: string; offset: number; expectedText: string; text: string }
  | {
      op: 'insertParagraphs';
      block: string;
      position: 'before' | 'after';
      paragraphs: (string | PptxNewParagraph)[];
    }
  | { op: 'deleteParagraph'; block: string }
  | { op: 'deleteObject'; block: string }
  | ({ op: 'setTextStyle'; style: PptxTextStyle } & PptxBlockTarget)
  | { op: 'setParagraphStyle'; block: string; style: PptxParagraphStyle }
  | { op: 'setShapeStyle'; block: string; fill?: string; stroke?: string }
  | { op: 'setBounds'; block: string; bounds: Rect }
  | {
      op: 'alignObjects';
      blocks: string[];
      align: (typeof objectAlignments)[number];
      relativeTo?: 'slide' | 'selection';
    }
  | { op: 'distributeObjects'; blocks: string[]; axis: 'horizontal' | 'vertical' }
  | { op: 'addSlide'; layoutFrom?: number }
  | { op: 'moveSlide'; slide: number; to: number }
  | { op: 'duplicateSlide'; slide: number }
  | { op: 'deleteSlide'; slide: number }
  | { op: 'setSpeakerNotes'; slide: number; text: string }
  | {
      op: 'addShape';
      slide: number;
      bounds: Rect;
      preset: (typeof shapePresets)[number];
      text?: string;
      fill?: string;
      stroke?: string;
      style?: PptxTextStyle;
    }
  | { op: 'addTextBox'; slide: number; bounds: Rect; text: string; style?: PptxTextStyle };

export type PptxOp =
  | PlannedOp
  | ({ op: 'formatText'; style: PptxTextStyle } & PptxBlockTarget)
  | { op: 'setParagraphStyle'; block: string; align: NonNullable<PptxParagraphStyle['align']> }
  | { op: 'insertParagraphs'; before?: string; after?: string; paragraphs: PptxNewParagraph[] }
  | { op: 'deleteBlock'; block: string }
  | { op: 'insertTable'; slide: number; bounds: Rect; rows: string[][] }
  | {
      op: 'editTable';
      block: string;
      action: 'insertRow' | 'deleteRow' | 'insertColumn' | 'deleteColumn';
      index: number;
      values?: string[];
    };
export type PptxOpName = PptxOp['op'];
export const requiresFreshModel = (name: string) =>
  [
    'moveSlide',
    'duplicateSlide',
    'deleteSlide',
    'addSlide',
    'insertParagraphs',
    'deleteBlock',
    'deleteParagraph',
    'splitParagraph',
    'joinParagraphs',
    'editTable',
    'insertTableRow',
    'insertTableColumn',
    'deleteTableRow',
    'deleteTableColumn',
    'mergeTableCells',
    'splitTableCell',
    'groupObjects',
    'ungroupObjects',
  ].includes(name);
export type PptxBlockId = string;

function normalizeOp(op: PptxOp, entries: ReturnType<typeof indexPptxBlocks>): PlannedOp {
  switch (op.op) {
    case 'formatText':
      return { ...op, op: 'setTextStyle' };
    case 'setParagraphStyle':
      return 'style' in op ? op : { op: op.op, block: op.block, style: { align: op.align } };
    case 'deleteBlock':
      return {
        op: entries.get(op.block)?.paragraph ? 'deleteParagraph' : 'deleteObject',
        block: op.block,
      };
    case 'insertTable':
      return { ...op, op: 'addTable' };
    case 'editTable': {
      const { block, index, action, values } = op;
      if (values !== undefined && action.startsWith('delete'))
        throw new Error('Only insertions accept values.');
      const extra = values === undefined ? {} : { values };
      switch (action) {
        case 'insertRow':
          return { op: 'insertTableRow', block, row: index, ...extra };
        case 'insertColumn':
          return { op: 'insertTableColumn', block, column: index, ...extra };
        case 'deleteRow':
          return { op: 'deleteTableRow', block, row: index };
        case 'deleteColumn':
          return { op: 'deleteTableColumn', block, column: index };
        default:
          throw new Error('Unsupported table action.');
      }
    }
    case 'insertParagraphs': {
      if ('block' in op) return op;
      if (!!op.before === !!op.after)
        throw new Error('Supply either before or after to choose the text body.');
      return {
        op: op.op,
        block: (op.before ?? op.after)!,
        position: op.before ? 'before' : 'after',
        paragraphs: op.paragraphs,
      };
    }
    default:
      return op;
  }
}
export interface PptxChange {
  operation: PlannedOp | { op: 'extension'; name: string };
  block: string;
  blocks?: string[];
  change: 'created' | 'changed' | 'removed';
  label: string;
  before: string;
  after: string;
}
export type PptxRefusalMode = 'abort' | 'skip';
export interface PptxOpError {
  index: number;
  op: string;
  code:
    | 'invalid_argument'
    | 'invalid_target'
    | 'protected'
    | 'quote_mismatch'
    | 'stale'
    | 'unsupported';
  message: string;
  block?: string;
}
export class PptxEditError extends Error {
  constructor(readonly error: PptxOpError) {
    super(error.message);
  }
}
export interface PptxOpResult {
  index: number;
  op: PptxOpName | 'extension';
  blocks: string[];
  changed: string[];
  created: string[];
  removed: string[];
}
export function describeResult(
  index: number,
  op: PptxOpResult['op'],
  change?: PptxChange,
): PptxOpResult {
  const blocks = change?.blocks ?? (change ? [change.block] : []);
  const result: PptxOpResult = { index, op, blocks, changed: [], created: [], removed: [] };
  if (!change) return result;
  if (op === 'splitParagraph' || op === 'joinParagraphs') {
    result.changed = [change.block];
    result[op === 'splitParagraph' ? 'created' : 'removed'] = blocks.slice(1);
  } else result[change.change] = blocks;
  return result;
}
export interface PptxApplyResult {
  ok: true;
  touched: string[];
  revision: number;
  changes: PptxChange[];
  results: PptxOpResult[];
  refused: PptxOpError[];
}
export function refusal(index: number, op: PptxOp, cause: unknown): PptxOpError {
  const message = cause instanceof Error ? cause.message : String(cause);
  const code = /locked|protected|read.only|linked|referenced|links to/i.test(message)
    ? 'protected'
    : /quote|occurrence/i.test(message)
      ? 'quote_mismatch'
      : /changed|stale/i.test(message)
        ? 'stale'
        : /not found|unknown target|out of range|choose a|invalid target/i.test(message)
          ? 'invalid_target'
          : /unsupported|not support|cannot|individually/i.test(message)
            ? 'unsupported'
            : 'invalid_argument';
  return {
    index,
    ...(op && typeof op === 'object' && 'block' in op && typeof op.block === 'string'
      ? { block: op.block }
      : {}),
    op: typeof op?.op === 'string' ? op.op : 'unknown',
    code,
    message,
  };
}

const coordKeys = ['x', 'y', 'width', 'height'] as const;
export function validBounds(value: Rect) {
  if (
    !value ||
    !coordKeys.every((k) => Number.isSafeInteger(value[k])) ||
    value.width <= 0 ||
    value.height <= 0
  )
    throw new Error('Bounds require integer EMUs and a positive width and height.');
}
export function textValue(value: unknown): string {
  if (typeof value !== 'string' || /[\u0000-\u0008\u000b\u000c\u000e-\u001f]/.test(value))
    throw new Error('Expected valid slide text.');
  return value.replace(/\r\n?/g, '\n');
}
export function color(value: unknown) {
  return typeof value === 'string' && /^#?[0-9a-f]{6}$/i.test(value);
}
export function validateStyle(style: PptxTextStyle | PptxParagraphStyle, paragraph = false) {
  if (!style || typeof style !== 'object' || !Object.keys(style).length)
    throw new Error('Supply style properties.');
  for (const [key, value] of Object.entries(style)) {
    const valid = paragraph
      ? (key === 'align' &&
          ['left', 'center', 'right', 'justify', 'distributed'].includes(value)) ||
        (key === 'bullet' && typeof value === 'boolean') ||
        (key === 'level' && Number.isInteger(value) && value >= 0 && value <= 8)
      : (['bold', 'italic', 'underline', 'strike'].includes(key) && typeof value === 'boolean') ||
        (key === 'color' && color(value)) ||
        (key === 'highlight' && (value === 'none' || color(value))) ||
        (key === 'fontSizePt' && Number.isFinite(value) && value >= 1 && value <= 4000) ||
        (key === 'fontFamily' && typeof value === 'string' && textValue(value).trim().length > 0);
    if (!valid) throw new Error('Invalid style property ' + key + '.');
  }
}
const formatBounds = (r: Rect) => coordKeys.map((k) => r[k]).join(', ');

export function locateQuote(text: string, find: string, occurrence?: number) {
  if (!find) throw new Error('Quote some existing text.');
  const n = occurrence ?? 1;
  if (!Number.isSafeInteger(n) || n < 1) throw new Error('Occurrence starts at one.');
  let start = -find.length;
  for (let i = 0; i < n; i++) {
    start = text.indexOf(find, start + find.length);
    if (start < 0) throw new Error('Quoted text not found. Read the slide again.');
  }
  if (occurrence === undefined && text.includes(find, start + find.length))
    throw new Error('The quote repeats. Specify occurrence.');
  return { start, end: start + find.length };
}

export function targetParagraph(target: PptxTarget): TextParagraph | undefined {
  const { node, paragraph } = target;
  if (!paragraph) return;
  if (node?.type === 'shape') return node.paragraphs?.[paragraph.index];
  if (node?.type === 'table')
    return node.rows[paragraph.row!]?.[paragraph.column!]?.paragraphs[paragraph.index];
}

export interface PlannedEdit {
  index: number;
  patches: SlidePatch[];
  change?: PptxChange;
}
export function planPptxOps(
  model: PresentationDocument,
  ops: readonly PptxOp[],
  mode: PptxRefusalMode = 'abort',
  excluded = new Map<number, PptxOpError>(),
) {
  if (model.format !== 'pptx') throw new Error('This presentation format is read only.');
  if (!Array.isArray(ops) || !ops.length || ops.length > 100)
    throw new Error('Supply a batch of 1 to 100 edits.');
  const index = indexPptxBlocks(model);
  const edits: PlannedEdit[] = [];
  const texts = new Map<string, string>(),
    bounds = new Map<string, Rect>(),
    notes = new Map<string, string>();
  const removed = new Set<string>();
  const getSlide = (n: number) => {
    const slide = Number.isInteger(n) && model.slides[n - 1];
    if (!slide || !slide.sourcePart) throw new Error('Slide number out of range.');
    return slide;
  };
  function editable(id: string) {
    const entry = index.get(id);
    if (!entry?.node || [...removed].some((block) => id === block || id.startsWith(block + '/')))
      throw new Error('Unknown target. Read the slide again.');
    if (!entry.block.editable) throw new Error('This target is read only.');
    return { ...entry, node: entry.node };
  }
  function one(op: PlannedOp, at: number): PlannedEdit {
    if (!op || typeof op !== 'object' || typeof op.op !== 'string')
      throw new Error('Invalid edit.');
    if (isNative(op)) return planNative(op, model, at, ops.length, removed);
    const patches: SlidePatch[] = [];
    const unchanged = { index: at, patches };
    function change(
      block: string,
      label: string,
      before: string,
      after: string,
      kind: PptxChange['change'] = 'changed',
      blocks?: string[],
    ): PlannedEdit {
      return {
        index: at,
        patches,
        change: {
          block,
          operation: op,
          change: kind,
          label,
          before,
          after,
          ...(blocks ? { blocks } : {}),
        },
      };
    }
    if (
      [
        'moveSlide',
        'addSlide',
        'duplicateSlide',
        'deleteSlide',
        'insertParagraphs',
        'deleteParagraph',
        'splitParagraph',
        'joinParagraphs',
      ].includes(op.op) &&
      ops.length !== 1
    )
      throw new Error('Send slide and paragraph order changes individually, then read again.');
    if (op.op === 'addSlide') {
      const from = getSlide(op.layoutFrom ?? model.slides.length);
      patches.push({ order: 'append', layoutFrom: from.sourcePart! });
      return change('', 'Add slide', '', 'Slide ' + (model.slides.length + 1), 'created');
    }
    if ('slide' in op) {
      const slide = getSlide(op.slide),
        part = slide.sourcePart!,
        id = pptxSlideId(slide);
      if (op.op === 'moveSlide') {
        getSlide(op.to);
        if (op.slide === op.to) return unchanged;
        patches.push({ order: 'move', slide: op.slide, to: op.to });
        return change(id, 'Move slide', 'Slide ' + op.slide, 'Slide ' + op.to);
      }
      if (op.op === 'duplicateSlide' || op.op === 'deleteSlide') {
        const copy = op.op === 'duplicateSlide';
        if (!copy && model.slides.length === 1) throw new Error('Keep at least one slide.');
        patches.push({ order: copy ? 'duplicate' : 'delete', slide: op.slide, part });
        const title = index.get(id)?.block.text || 'Slide ' + op.slide;
        return copy
          ? change('', 'Duplicate slide ' + op.slide, '', title, 'created')
          : change(id, 'Delete slide ' + op.slide, title, '', 'removed');
      }
      if (op.op === 'setSpeakerNotes') {
        const before = notes.get(id) ?? slide.notes?.map((n) => n.text).join('\n') ?? '';
        const text = textValue(op.text);
        if (text === before) return unchanged;
        patches.push({ order: 'notes', part, text });
        notes.set(id, text);
        return change(
          id + '/note1',
          'Speaker notes · Slide ' + op.slide,
          before,
          text,
          !text ? 'removed' : before ? 'changed' : 'created',
        );
      }
      if (op.op !== 'addTextBox' && op.op !== 'addShape')
        throw new Error('Unknown edit operation.');
      validBounds(op.bounds);
      if (op.style !== undefined) validateStyle(op.style);
      if (op.op === 'addShape') {
        if (!shapePresets.includes(op.preset)) throw new Error('Unsupported shape preset.');
        for (const value of [op.fill, op.stroke])
          if (value !== undefined && value !== 'none' && !color(value))
            throw new Error('Invalid shape color.');
      }
      const text = textValue(op.op === 'addShape' ? (op.text ?? '') : op.text);
      patches.push({ part, addShape: { ...op, text } });
      const label = op.op === 'addShape' ? op.preset : 'text box';
      return change(
        id,
        'Add ' + label + ' on slide ' + op.slide,
        '',
        text || formatBounds(op.bounds),
        'created',
      );
    }
    if (op.op === 'alignObjects' || op.op === 'distributeObjects' || op.op === 'setBounds') {
      const ids = op.op === 'setBounds' ? [op.block] : op.blocks;
      const min =
        op.op === 'distributeObjects'
          ? 3
          : op.op === 'alignObjects' && op.relativeTo !== 'slide'
            ? 2
            : 1;
      if (
        !Array.isArray(ids) ||
        ids.length < min ||
        ids.length > 100 ||
        new Set(ids).size !== ids.length
      )
        throw new Error('Select ' + min + ' to 100 distinct objects.');
      const targets = ids.map((id) => {
        const entry = editable(id);
        if (entry.paragraph || !entry.block.bounds) throw new Error('Choose an object for layout.');
        const from = bounds.get(id) ?? entry.block.bounds;
        return { ...entry, id, from, to: { ...from } };
      });
      const first = targets[0]!;
      if (op.op === 'setBounds') first.to = op.bounds;
      else {
        const parent = (path: string) => path.split('.').slice(0, -1).join('.');
        if (
          targets.some(
            (t) => t.block.slide !== first.block.slide || parent(t.path!) !== parent(first.path!),
          )
        )
          throw new Error('Choose objects on one slide in the same group.');
        if (op.op === 'alignObjects') {
          if (
            !objectAlignments.includes(op.align) ||
            !['slide', 'selection'].includes(op.relativeTo ?? 'selection')
          )
            throw new Error('Invalid alignment.');
          const slide = op.relativeTo === 'slide';
          if (slide && parent(first.path!))
            throw new Error('Choose top-level objects to align to a slide.');
          const vertical = ['top', 'middle', 'bottom'].includes(op.align);
          const axis = vertical ? 'y' : 'x',
            size = vertical ? 'height' : 'width';
          const start = slide ? 0 : Math.min(...targets.map((t) => t.from[axis]));
          const end = slide
            ? vertical
              ? model.size.heightEmu
              : model.size.widthEmu
            : Math.max(...targets.map((t) => t.from[axis] + t.from[size]));
          for (const t of targets)
            t.to[axis] = ['left', 'top'].includes(op.align)
              ? start
              : ['right', 'bottom'].includes(op.align)
                ? end - t.from[size]
                : Math.round((start + end - t.from[size]) / 2);
        } else {
          if (!['horizontal', 'vertical'].includes(op.axis))
            throw new Error('Invalid distribution direction.');
          const axis = op.axis === 'horizontal' ? 'x' : 'y',
            size = axis === 'x' ? 'width' : 'height';
          targets.sort((a, b) => a.from[axis] - b.from[axis]);
          const last = targets.at(-1)!.from;
          let cursor = targets[0]!.from[axis];
          const gap =
            (last[axis] + last[size] - cursor - targets.reduce((n, t) => n + t.from[size], 0)) /
            (targets.length - 1);
          for (const t of targets) {
            t.to[axis] = Math.round(cursor);
            cursor += t.from[size] + gap;
          }
        }
      }
      for (const t of targets) {
        validBounds(t.to);
        if (formatBounds(t.from) === formatBounds(t.to)) continue;
        patches.push({
          node: { ...t.node, transform: { ...t.node.transform, ...t.from } },
          bounds: t.to,
        });
      }
      if (!patches.length) return unchanged;
      for (const t of targets) bounds.set(t.id, t.to);
      const label =
        op.op === 'setBounds'
          ? 'Set bounds'
          : op.op === 'alignObjects'
            ? 'Align ' + op.align
            : 'Distribute ' + op.axis;
      return change(
        first.id,
        label + ' · Slide ' + first.block.slide,
        targets.map((t) => formatBounds(t.from)).join('\n'),
        targets.map((t) => formatBounds(t.to)).join('\n'),
        'changed',
        ids,
      );
    }
    const entry = editable(op.block);
    const { node, block, paragraph } = entry;
    const label = 'Slide ' + block.slide + ' · ' + (node.name || node.type);
    if (op.op === 'setShapeStyle') {
      if (paragraph || node.type !== 'shape') throw new Error('Choose a shape to style.');
      if (op.fill === undefined && op.stroke === undefined)
        throw new Error('Supply fill or stroke.');
      for (const v of [op.fill, op.stroke])
        if (v !== undefined && v !== 'none' && !color(v)) throw new Error('Invalid shape color.');
      const fill =
        node.fill?.type === 'solid' ? node.fill.color.value : (node.fill?.type ?? 'inherited');
      const stroke = node.line?.color?.value ?? 'inherited';
      patches.push({ node, shapeStyle: op });
      return change(
        block.id,
        'Style · ' + label,
        'Fill ' + fill + ', stroke ' + stroke,
        'Fill ' + (op.fill ?? fill) + ', stroke ' + (op.stroke ?? stroke),
      );
    }
    if (op.op === 'deleteObject') {
      if (
        paragraph ||
        entry.path?.includes('.') ||
        !['shape', 'image', 'table', 'chart'].includes(node.type) ||
        (node.type === 'image' && (node.ink || node.model3d))
      )
        throw new Error('Choose a top-level shape, connector, picture, table or chart to delete.');
      patches.push({ node, remove: true });
      removed.add(block.id);
      return change(
        block.id,
        'Delete ' + (node.editing?.kind === 'connector' ? 'connector' : node.type) + ' · ' + label,
        block.text,
        '',
        'removed',
      );
    }
    if (!paragraph) throw new Error('Choose a paragraph for text editing.');
    const before = texts.get(block.id) ?? block.text;
    const target = { ...paragraph, expectedText: before, text: before };
    if (op.op === 'splitParagraph') {
      const cut = locateQuote(before, textValue(op.find), op.occurrence).start;
      patches.push({ node, paragraph: { ...target, split: cut } });
      const next = block.id.replace(/\/p\d+$/, '/p' + (paragraph.index + 2));
      return change(
        block.id,
        'Split paragraph · ' + label,
        before,
        before.slice(0, cut) + '\n' + before.slice(cut),
        'changed',
        [block.id, next],
      );
    }
    if (op.op === 'joinParagraphs') {
      const next = editable(op.next);
      if (!next.paragraph || op.next !== block.id.replace(/\/p\d+$/, '/p' + (paragraph.index + 2)))
        throw new Error('Choose the next paragraph of the same text body.');
      const separator = textValue(op.text ?? '');
      patches.push({ node, paragraph: { ...target, join: separator } });
      return change(
        block.id,
        'Join paragraphs · ' + label,
        before + '\n' + next.block.text,
        before + separator + next.block.text,
        'changed',
        [block.id, op.next],
      );
    }
    if (op.op === 'insertParagraphs' || op.op === 'deleteParagraph') {
      if (op.op === 'deleteParagraph') {
        patches.push({ node, paragraph: { ...target, remove: true } });
        return change(block.id, 'Delete paragraph · ' + label, before, '', 'removed');
      }
      if (
        !['before', 'after'].includes(op.position) ||
        !Array.isArray(op.paragraphs) ||
        !op.paragraphs.length ||
        op.paragraphs.length > 100
      )
        throw new Error('Supply a position and 1 to 100 paragraphs.');
      const lines = op.paragraphs.map((p) => {
        if (typeof p === 'string') return { text: textValue(p) };
        if (
          !p ||
          typeof p !== 'object' ||
          Object.keys(p).some((k) => !['text', 'align'].includes(k))
        )
          throw new Error('Supply paragraph text and optional alignment.');
        if (p.align !== undefined) validateStyle({ align: p.align }, true);
        return { ...p, text: textValue(p.text) };
      });
      patches.push({ node, paragraph: { ...target, insert: { lines, position: op.position } } });
      const start = paragraph.index + (op.position === 'before' ? 1 : 2);
      const blocks = lines.map((_, i) => block.id.replace(/\/p\d+$/, '/p' + (start + i)));
      return change(
        blocks[0]!,
        'Insert paragraphs ' + op.position + ' · ' + label,
        '',
        lines.map((line) => line.text).join('\n'),
        'created',
        blocks,
      );
    }
    if (op.op === 'setTextStyle' || op.op === 'setParagraphStyle') {
      validateStyle(op.style, op.op === 'setParagraphStyle');
      const range =
        op.op === 'setTextStyle' && op.find !== undefined
          ? locateQuote(before, textValue(op.find), op.occurrence)
          : undefined;
      patches.push({
        node,
        paragraph: {
          ...target,
          ...(op.op === 'setTextStyle' ? { textStyle: op.style } : { paragraphStyle: op.style }),
          ...(range ? { range } : {}),
        },
      });
      const subject = range ? before.slice(range.start, range.end) : before;
      return change(
        block.id,
        'Format · ' + label,
        subject,
        subject +
          '\n' +
          Object.entries(op.style)
            .map(([k, v]) => k + ' = ' + v)
            .join(', '),
      );
    }
    let after: string;
    if (op.op === 'setText') after = textValue(op.text);
    else if (op.op === 'replaceText') {
      if (typeof op.find !== 'string' || !op.find)
        throw new Error(
          'replaceText requires "find". Copy the exact existing text from the target paragraph.',
        );
      if (typeof op.replace !== 'string')
        throw new Error(
          'replaceText requires "replace". Supply the new text or an empty string to delete the match.',
        );
      const { start, end } = locateQuote(before, textValue(op.find), op.occurrence);
      after = before.slice(0, start) + textValue(op.replace) + before.slice(end);
    } else if (op.op === 'insertAtOffset') {
      if (before !== op.expectedText) throw new Error('The paragraph changed. Read it again.');
      if (
        !Number.isSafeInteger(op.offset) ||
        op.offset < 0 ||
        op.offset > before.length ||
        /[\uDC00-\uDFFF]/.test(before[op.offset] ?? '')
      )
        throw new Error('Invalid UTF-16 offset.');
      after = before.slice(0, op.offset) + textValue(op.text) + before.slice(op.offset);
    } else throw new Error('Unknown edit operation.');
    if (before === after) return unchanged;
    patches.push({ node, paragraph: { ...target, text: after } });
    texts.set(block.id, after);
    return change(block.id, label, before, after);
  }
  for (const [i, op] of (ops as readonly PptxOp[]).entries()) {
    if (excluded.has(i)) continue;
    try {
      edits.push(one(normalizeOp(op, index), i));
    } catch (error) {
      const reason = refusal(i, op, error);
      if (mode !== 'skip') throw new PptxEditError(reason);
      excluded.set(i, reason);
    }
  }
  return { edits, changes: edits.flatMap((e) => (e.change ? [e.change] : [])) };
}
