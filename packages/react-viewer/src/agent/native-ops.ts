import type { Rect, PresentationDocument } from '@extend-ai/react-pptx-model';
import type { JsonSchema } from './tool';
import type { PptxTextStyle, PlannedEdit, PptxChange } from './ops';
import { matchesSchema } from './schema';
import { indexPptxBlocks, pptxSlideId } from './read';

const string = { type: 'string' };
const integer = { type: 'integer' };
const bool = { type: 'boolean' };
const number = { type: 'number' };
const list = (items: JsonSchema) => ({ type: 'array', items });
const choice = (...values: string[]) => ({ type: 'string', enum: values });
const obj = (properties: Record<string, JsonSchema>, required: string[] = []) => ({
  type: 'object',
  properties,
  required,
  additionalProperties: false,
});
const rgbSlots = [
  'dk1',
  'lt1',
  'dk2',
  'lt2',
  'accent1',
  'accent2',
  'accent3',
  'accent4',
  'accent5',
  'accent6',
  'hlink',
  'folHlink',
] as const;
const rect = obj({ x: integer, y: integer, width: integer, height: integer }, [
  'x',
  'y',
  'width',
  'height',
]);
const strings = list(string);
const textStyle = obj({
  bold: bool,
  italic: bool,
  underline: bool,
  strike: bool,
  fontSizePt: number,
  fontFamily: string,
  color: string,
});
export interface PptxCrop {
  left?: number;
  top?: number;
  right?: number;
  bottom?: number;
}
export interface PptxChartSeries {
  name: string;
  values: number[];
}
export interface PptxAnimation {
  block: string;
  effect: 'appear' | 'disappear' | 'fadeIn' | 'fadeOut' | 'wipeIn' | 'wipeOut';
  trigger?: 'onClick' | 'withPrevious' | 'afterPrevious';
  durationMs?: number;
  delayMs?: number;
}
interface Inputs {
  slide: number;
  block: string;
  blocks: string[];
  bounds: Rect;
  fill: string;
  stroke: string;
  style: PptxTextStyle;
  data: string;
  sourceBlock: string;
  altText: string;
  crop: PptxCrop;
  rows: string[][];
  row: number;
  column: number;
  endRow: number;
  endColumn: number;
  values: string[];
  vertical: 'top' | 'middle' | 'bottom';
  chartType: 'column' | 'bar' | 'line' | 'pie' | 'area' | 'doughnut';
  categories: string[];
  series: PptxChartSeries[];
  title: string;
  colors: Partial<Record<(typeof rgbSlots)[number], string>>;
  majorFont: string;
  minorFont: string;
  name: string;
  background: string;
  layoutId: string;
  scope: 'master' | 'layout';
  placeholder: number;
  text: string;
  placeholderType: 'title' | 'subTitle' | 'body' | 'obj' | 'pic';
  effect: 'none' | 'fade' | 'push' | 'wipe' | 'split' | 'cut' | 'dissolve' | 'cover' | 'uncover';
  direction: 'left' | 'right' | 'up' | 'down';
  durationMs: number;
  advanceOnClick: boolean;
  advanceAfterMs: number;
  animations: PptxAnimation[];
  connector: 'straight' | 'elbow' | 'curved';
  startSite: number;
  endSite: number;
  arrow: boolean;
  url: string;
  targetSlide: number;
  remove: boolean;
  find: string;
  occurrence: number;
}
const fields: Record<keyof Inputs, JsonSchema> = {
  slide: integer,
  block: string,
  blocks: strings,
  bounds: rect,
  fill: string,
  stroke: string,
  style: textStyle,
  data: {
    type: 'string',
    description: 'Base64 PNG, JPEG or GIF bytes or a base64 image data URI.',
  },
  sourceBlock: string,
  altText: string,
  crop: obj({ left: number, top: number, right: number, bottom: number }),
  rows: list(strings),
  row: integer,
  column: integer,
  endRow: integer,
  endColumn: integer,
  values: strings,
  vertical: choice('top', 'middle', 'bottom'),
  chartType: choice('column', 'bar', 'line', 'pie', 'area', 'doughnut'),
  categories: strings,
  series: list(obj({ name: string, values: list(number) }, ['name', 'values'])),
  title: string,
  colors: obj(Object.fromEntries(rgbSlots.map((k) => [k, string]))),
  majorFont: string,
  minorFont: string,
  name: string,
  background: string,
  layoutId: string,
  scope: choice('master', 'layout'),
  placeholder: integer,
  text: string,
  placeholderType: choice('title', 'subTitle', 'body', 'obj', 'pic'),
  effect: choice('none', 'fade', 'push', 'wipe', 'split', 'cut', 'dissolve', 'cover', 'uncover'),
  direction: choice('left', 'right', 'up', 'down'),
  durationMs: integer,
  advanceOnClick: bool,
  advanceAfterMs: integer,
  animations: list(
    obj(
      {
        block: string,
        effect: choice('appear', 'disappear', 'fadeIn', 'fadeOut', 'wipeIn', 'wipeOut'),
        trigger: choice('onClick', 'withPrevious', 'afterPrevious'),
        durationMs: integer,
        delayMs: integer,
      },
      ['block', 'effect'],
    ),
  ),
  connector: choice('straight', 'elbow', 'curved'),
  startSite: integer,
  endSite: integer,
  arrow: bool,
  url: string,
  targetSlide: integer,
  remove: bool,
  find: string,
  occurrence: integer,
};
function spec<const R extends (keyof Inputs)[], const O extends (keyof Inputs)[]>(
  required: R,
  optional: O,
  description: string,
) {
  return { required, optional, description };
}
const defs = {
  addImage: spec(['slide', 'bounds'], ['data', 'sourceBlock', 'altText', 'crop'], 'Add image'),
  replaceImage: spec(['block'], ['data', 'sourceBlock', 'altText', 'crop'], 'Replace image'),
  cropImage: spec(['block', 'crop'], [], 'Crop image'),
  addTable: spec(['slide', 'bounds', 'rows'], [], 'Add table'),
  insertTableRow: spec(['block', 'row'], ['values'], 'Insert row'),
  insertTableColumn: spec(['block', 'column'], ['values'], 'Insert column'),
  deleteTableRow: spec(['block', 'row'], [], 'Delete row'),
  deleteTableColumn: spec(['block', 'column'], [], 'Delete column'),
  mergeTableCells: spec(['block', 'row', 'column', 'endRow', 'endColumn'], [], 'Merge cells'),
  splitTableCell: spec(['block', 'row', 'column'], [], 'Split cell'),
  setCellStyle: spec(
    ['block', 'row', 'column'],
    ['fill', 'stroke', 'style', 'vertical'],
    'Style cell',
  ),
  addChart: spec(['slide', 'bounds', 'chartType', 'categories', 'series'], ['title'], 'Add chart'),
  setChartData: spec(['block', 'categories', 'series'], ['title'], 'Replace chart data'),
  setTheme: spec(['slide'], ['colors', 'majorFont', 'minorFont'], 'Edit shared theme'),
  setMaster: spec(['slide'], ['name', 'background'], 'Edit shared master'),
  setLayout: spec(['slide'], ['name', 'background'], 'Edit shared layout'),
  setSlideLayout: spec(['slide', 'layoutId'], [], 'Change slide layout'),
  addPlaceholder: spec(
    ['slide', 'scope', 'placeholderType', 'bounds'],
    ['text', 'style', 'fill'],
    'Add shared placeholder',
  ),
  setPlaceholder: spec(
    ['slide', 'scope', 'placeholder'],
    ['bounds', 'text', 'style', 'fill'],
    'Edit shared placeholder',
  ),
  setTransition: spec(
    ['slide', 'effect'],
    ['direction', 'durationMs', 'advanceOnClick', 'advanceAfterMs'],
    'Set transition',
  ),
  setAnimations: spec(['slide', 'animations'], [], 'Replace animation sequence'),
  groupObjects: spec(['blocks'], ['name'], 'Group objects'),
  ungroupObjects: spec(['block'], [], 'Ungroup objects'),
  addConnector: spec(
    ['blocks'],
    ['connector', 'startSite', 'endSite', 'stroke', 'arrow'],
    'Add connector',
  ),
  setConnector: spec(
    ['block', 'blocks'],
    ['connector', 'startSite', 'endSite', 'stroke', 'arrow'],
    'Reconnect objects',
  ),
  setHyperlink: spec(
    ['block'],
    ['url', 'targetSlide', 'remove', 'find', 'occurrence'],
    'Edit hyperlink',
  ),
};
type Def = typeof defs;
export type PptxNativeOp = {
  [K in keyof Def]: { op: K } & Pick<Inputs, Def[K]['required'][number]> &
    Partial<Pick<Inputs, Def[K]['optional'][number]>>;
}[keyof Def];
export const nativeNames = Object.keys(defs) as (keyof Def)[];
export const nativeFields = Object.fromEntries(
  Object.entries(fields).filter(
    ([key]) =>
      ![
        'slide',
        'block',
        'blocks',
        'bounds',
        'fill',
        'stroke',
        'style',
        'text',
        'find',
        'occurrence',
      ].includes(key),
  ),
);
export const nativeHelp =
  nativeNames
    .map((name) => {
      const { required, optional } = defs[name];
      return name + '(' + [...required, ...optional.map((k) => k + '?')].join(',') + ')';
    })
    .join(', ') +
  '. Use 1-based table indices, inserting before that position. Crop uses fractions. For images use data or an existing picture sourceBlock. Use two shape blocks for connector endpoints. Hyperlinks take one of url, targetSlide, remove=true. Theme, master, layout and placeholder edits affect all sharing slides. setAnimations replaces the sequence, [] clears. Send table structure and grouping operations individually.';
export function isNative(op: { op: string }): op is PptxNativeOp {
  return Object.hasOwn(defs, op.op);
}
export type NativePatch = {
  native: PptxNativeOp;
  part: string;
  model: PresentationDocument;
  slide: number;
};
export function planNative(
  op: PptxNativeOp,
  model: PresentationDocument,
  index: number,
  batchSize: number,
  removed: Set<string>,
): PlannedEdit {
  const { required, optional, description } = defs[op.op];
  const schema = obj(
    { op: string, ...Object.fromEntries([...required, ...optional].map((k) => [k, fields[k]])) },
    required,
  );
  if (!matchesSchema(schema, op))
    throw new Error(
      'Invalid arguments for ' + op.op + '. Required fields include ' + required.join(', ') + '.',
    );
  if (
    batchSize > 1 &&
    /^(insertTable|deleteTable|mergeTable|splitTable|groupObjects|ungroupObjects)/.test(op.op)
  )
    throw new Error('Send structural changes individually.');
  const entries = indexPptxBlocks(model);
  const targets = [
    ...('block' in op ? [op.block] : []),
    ...('blocks' in op ? op.blocks : []),
    ...(op.op === 'setAnimations' ? op.animations.map((a) => a.block) : []),
  ];
  const number = 'slide' in op ? op.slide : entries.get(targets[0]!)?.block.slide;
  const slide = number && model.slides[number - 1];
  if (!number || !slide || !slide.sourcePart) throw new Error('Slide or target not found.');
  for (const id of targets) {
    const t = entries.get(id);
    if (
      !t?.node ||
      t.block.slide !== number ||
      [...removed].some((key) => id === key || id.startsWith(key + '/')) ||
      (t.paragraph && op.op !== 'setHyperlink')
    )
      throw new Error('Choose objects on the same slide.');
    if (!t.block.editable) throw new Error('This target is read only.');
  }
  const created = ['addChart', 'addTable', 'addImage', 'groupObjects', 'addConnector'].includes(
    op.op,
  );
  const id = created ? pptxSlideId(slide) : (targets[0] ?? pptxSlideId(slide));
  const change: PptxChange = {
    operation: op,
    block: id,
    label: description + ' · Slide ' + number,
    change: created ? 'created' : 'changed',
    before: created ? '' : (entries.get(id)?.block.text ?? ''),
    after: description,
  };
  return { index, change, patches: [{ native: op, model, part: slide.sourcePart, slide: number }] };
}
