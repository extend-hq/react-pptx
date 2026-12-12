import type { JsonSchema } from './tool';
import { objectAlignments, shapePresets, type PptxOpName } from './ops';
import { nativeSpecs, nativeNames, nativeFields } from './native-ops';
export const integer = { type: 'integer' };
export const string = { type: 'string' };
export const object = (
  properties: Record<string, JsonSchema>,
  required: string[] = [],
): JsonSchema => ({
  type: 'object',
  properties,
  required,
  additionalProperties: false,
});
const editSchema = object(
  {
    revision: {
      ...integer,
      description: 'Optional revision from a read or find. Defaults to the last observed revision.',
    },
    onRefusal: { type: 'string', enum: ['abort', 'skip'] },
    ops: {
      type: 'array',
      items: object(
        {
          op: { type: 'string' },
          next: string,
          after: string,
          before: string,
          block: {
            type: 'string',
            description:
              'Target id from read. Text edits use a paragraph id. Bounds edits use an object id.',
          },
          blocks: { type: 'array', items: string },
          align: { type: 'string', enum: [...objectAlignments, 'justify', 'distributed'] },
          relativeTo: { type: 'string', enum: ['selection', 'slide'] },
          axis: { type: 'string', enum: ['horizontal', 'vertical'] },
          preset: { type: 'string', enum: [...shapePresets] },
          fill: string,
          stroke: string,
          offset: integer,
          expectedText: string,
          position: { type: 'string', enum: ['before', 'after'] },
          paragraphs: {
            type: 'array',
            items: object(
              {
                align: {
                  type: 'string',
                  enum: ['left', 'center', 'right', 'justify', 'distributed'],
                },
                text: string,
              },
              ['text'],
            ),
          },
          action: {
            type: 'string',
            enum: ['insertRow', 'deleteRow', 'insertColumn', 'deleteColumn'],
          },
          index: { type: 'integer', description: 'One-based row or column position.' },
          style: object({
            bold: { type: 'boolean' },
            italic: { type: 'boolean' },
            underline: { type: 'boolean' },
            strike: { type: 'boolean' },
            color: string,
            highlight: {
              ...string,
              description: 'Six-digit RGB color, or "none" to remove highlighting.',
            },
            fontFamily: string,
            fontSizePt: { type: 'number' },
            align: { type: 'string', enum: ['left', 'center', 'right', 'justify', 'distributed'] },
            bullet: { type: 'boolean' },
            level: integer,
          }),
          find: { ...string, description: 'Exact existing text in the target paragraph.' },
          occurrence: integer,
          slide: integer,
          to: integer,
          layoutFrom: integer,
          bounds: object({ x: integer, y: integer, width: integer, height: integer }, [
            'x',
            'y',
            'width',
            'height',
          ]),
          ...nativeFields,
          text: string,
          replace: {
            ...string,
            description: 'New text to put in place of find. Use an empty string to delete it.',
          },
        },
        ['op'],
      ),
    },
  },
  ['ops'],
);

const common = {
  replaceText: 'block find occurrence? replace',
  setText: 'block text',
  formatText: 'block find? occurrence? style',
  setParagraphStyle: 'block align? style?',
  insertParagraphs: 'before? after? paragraphs',
  deleteBlock: 'block',
  insertTable: 'slide bounds rows',
  editTable: 'block action index values?',
  splitParagraph: 'block find occurrence?',
  joinParagraphs: 'block next text?',
  insertAtOffset: 'block offset expectedText text',
  setShapeStyle: 'block fill? stroke?',
  setBounds: 'block bounds',
  alignObjects: 'blocks align relativeTo?',
  distributeObjects: 'blocks axis',
  addTextBox: 'slide bounds style? text',
  addShape: 'slide preset bounds fill? stroke? style? text?',
  moveSlide: 'slide to',
  addSlide: 'layoutFrom?',
  deleteSlide: 'slide',
  duplicateSlide: 'slide',
  setSpeakerNotes: 'slide text',
  deleteParagraph: 'block',
  deleteObject: 'block',
  setTextStyle: 'block find? occurrence? style',
} satisfies Record<Exclude<PptxOpName, keyof typeof nativeSpecs>, string>;
const aliases = new Set<PptxOpName>([
  'deleteParagraph',
  'deleteObject',
  'setTextStyle',
  'addTable',
  'insertTableRow',
  'insertTableColumn',
  'deleteTableRow',
  'deleteTableColumn',
]);
export const operationNames: PptxOpName[] = [
  ...(Object.keys(common) as (keyof typeof common)[]),
  ...nativeNames,
];
function signature(name: PptxOpName): string[] {
  if (Object.hasOwn(common, name)) return common[name as keyof typeof common].split(' ');
  const spec = nativeSpecs[name as keyof typeof nativeSpecs];
  return [...spec.required, ...spec.optional.filter((k) => k !== 'author').map((k) => k + '?')];
}
const help: Partial<Record<PptxOpName, string>> = {
  replaceText:
    'Supply block, find and replace together. Copy find exactly from the paragraph. Count repeated matches from one.',
  setText: 'Rewrite a whole paragraph or cell paragraph.',
  formatText:
    'Format a quote or a whole paragraph. Set only the properties to change. Set highlight to "none" to remove mixed highlight colors.',
  setParagraphStyle: 'Use align or supply style with align, bullet and level.',
  insertParagraphs:
    'Specify one anchor paragraph and supply paragraphs as objects with text and optional align.',
  splitParagraph: 'Split immediately before the exact quote.',
  joinParagraphs: 'Join adjacent paragraphs in one text body with optional separator text.',
  deleteBlock: 'Remove a paragraph or top-level object. Ungroup a group first.',
  insertTable: 'Use a rectangular array of strings.',
  editTable:
    'Use a one-based index. Insert before that position or at count + 1 to append. Split merged cells first.',
  addComment: 'Place a slide comment at the object. A quote checks the current text.',
  addImage: 'Provide base64 image data or copy an existing image by sourceBlock.',
  replaceImage: 'Use data or sourceBlock.',
  cropImage: 'Supply fractions trimmed from each edge.',
  setChartData: 'Replace the complete category dataset and update the embedded workbook.',
  setTheme: 'Changes every slide sharing this theme.',
  setMaster: 'Changes every slide sharing this master.',
  setLayout: 'Changes every slide using this layout.',
  setPlaceholder: 'Use the shared placeholder id returned by a slide read.',
  setAnimations: 'Replaces the slide sequence. An empty list clears it.',
  addConnector: 'Supply two shape ids, start then end.',
  setHyperlink: 'Choose one of url, targetSlide or remove=true.',
};
export function toolContract(
  operations: readonly PptxOpName[] | undefined,
  refusal?: 'skip' | 'abort',
  proposing = false,
) {
  const enabled = operationNames.filter((name) =>
    operations ? operations.includes(name) : !aliases.has(name),
  );
  const schema = structuredClone(editSchema);
  if (refusal) delete schema.properties!.onRefusal;
  const fields = schema.properties!.ops!.items!.properties!;
  fields.op!.enum = enabled;
  const keep = new Set([
    'op',
    ...enabled.flatMap((name) => signature(name).map((k) => k.replace(/\?$/, ''))),
  ]);
  for (const key of Object.keys(fields)) if (!keep.has(key)) delete fields[key];
  if (fields.style) {
    const paragraph = enabled.includes('setParagraphStyle');
    const text = enabled.some(
      (name) => name !== 'setParagraphStyle' && signature(name).some((k) => k.startsWith('style')),
    );
    for (const key of Object.keys(fields.style.properties!))
      if (['bullet', 'level', 'align'].includes(key) ? !paragraph : !text)
        delete fields.style.properties![key];
  }
  if (fields.align)
    fields.align.enum = [
      ...new Set([
        ...(enabled.includes('alignObjects') ? objectAlignments : []),
        ...(enabled.includes('setParagraphStyle')
          ? ['left', 'right', 'center', 'justify', 'distributed']
          : []),
      ]),
    ];
  const description = [
    proposing
      ? 'Propose edits for review. Only the user can apply them by accepting the proposal.'
      : 'Edit the open presentation.',
    'Send ordered ops. ' +
      (refusal === 'abort'
        ? 'Any refusal aborts the batch.'
        : 'Valid edits proceed independently by default. Retry only refused edits.'),
    'Use one-based slide, row and column numbers. Bounds use integer EMUs (914400 per inch). Use the positions left by earlier edits. Read again for new ids.',
    ...enabled.map(
      (name) => '- ' + name + ' {' + signature(name).join(', ') + '} ' + (help[name] ?? ''),
    ),
  ].join('\n');
  return { schema, description, enabled };
}
