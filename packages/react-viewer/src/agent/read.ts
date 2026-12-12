import type {
  PresentationDocument,
  PresentationSlide,
  Rect,
  SlideNode,
  TextParagraph,
} from '@extend-ai/react-pptx-model';

export interface PptxBlock {
  id: string;
  slide: number;
  kind: SlideNode['type'] | 'paragraph' | 'note' | 'slide';
  text: string;
  bounds?: Rect;
  editable: boolean;
  style?: {
    align?: TextParagraph['alignment'];
    bullet?: boolean;
    level?: number;
    runs: {
      hyperlink?: string;
      start: number;
      length: number;
      bold?: boolean;
      italic?: boolean;
      underline?: boolean;
      strike?: boolean;
      fontFamily?: string;
      fontSizePt?: number;
      color?: string;
      highlight?: string;
    }[];
  };
  layoutId?: string;
  masterId?: string;
  transition?: string;
  animated?: boolean;
  cell?: {
    row: number;
    column: number;
    rowSpan: number;
    columnSpan: number;
    fill?: string;
    vertical?: string;
  };
  hyperlink?: string;
  crop?: Extract<SlideNode, { type: 'image' }>['crop'];
  chart?: {
    type: string;
    title?: string;
    series: Extract<SlideNode, { type: 'chart' }>['series'];
    truncated: boolean;
  };
  table?: { rows: number; columns: number };
  connector?: { start?: string; end?: string };
  children?: string[];
  preset?: string;
  fill?: string;
  stroke?: string;
}

export interface PptxTarget {
  block: PptxBlock;
  path?: string;
  node?: SlideNode;
  paragraph?: { index: number; row?: number; column?: number };
}

const indexes = new WeakMap<PresentationDocument, Map<string, PptxTarget>>();

export function pptxSlideId(slide: PresentationSlide): string {
  return slide.sourcePart ? encodeURIComponent(slide.sourcePart) : slide.id;
}
export function pptxObjectId(slide: PresentationSlide, node: SlideNode, path: string): string {
  const id =
    node.sourceId && node.sourcePart === slide.sourcePart
      ? 'o' + encodeURIComponent(node.sourceId)
      : 'v' + path;
  return pptxSlideId(slide) + '/' + id;
}

export function indexPptxBlocks(model: PresentationDocument): ReadonlyMap<string, PptxTarget> {
  const cached = indexes.get(model);
  if (cached) return cached;
  const index = new Map<string, PptxTarget>();
  const add = (target: PptxTarget) => index.set(target.block.id, target);
  model.slides.forEach((slide, i) => {
    const number = i + 1;
    const slideId = pptxSlideId(slide);
    const writable = model.format === 'pptx';
    add({
      block: {
        id: slideId,
        slide: number,
        kind: 'slide',
        ...(slide.layoutId ? { layoutId: slide.layoutId } : {}),
        ...(slide.masterId ? { masterId: slide.masterId } : {}),
        ...(slide.transition?.effect ? { transition: slide.transition.effect.kind } : {}),
        ...(slide.timing ? { animated: true } : {}),
        text:
          slide.name ||
          slide.nodes
            .flatMap((node) =>
              node.type === 'shape' && node.sourcePart === slide.sourcePart
                ? (node.paragraphs?.map((p) =>
                    p.runs
                      .map((r) => r.text)
                      .join('')
                      .trim(),
                  ) ?? [])
                : [],
            )
            .find(Boolean)
            ?.slice(0, 160) ||
          '',
        editable: writable && !!slide.sourcePart,
      },
    });
    const visit = (node: SlideNode, path: string, parentLocked: boolean) => {
      const id = pptxObjectId(slide, node, path);
      const locks = node.editing?.locks;
      const own =
        writable &&
        !!node.sourceId &&
        !!node.sourcePart &&
        node.sourcePart === slide.sourcePart &&
        node.type !== 'unknown' &&
        node.editing?.kind !== 'contentPart' &&
        !parentLocked &&
        !locks?.noSelection;
      const { x, y, width, height } = node.transform;
      const label =
        node.type === 'chart'
          ? [node.title, ...node.series.map((s) => s.name)].filter(Boolean).join(' · ')
          : node.altText;
      add({
        node,
        path,
        block: {
          id,
          slide: number,
          kind: node.type,
          ...(node.hyperlink ? { hyperlink: node.hyperlink } : {}),
          ...(node.type === 'image' && node.crop ? { crop: node.crop } : {}),
          ...(node.type === 'group'
            ? { children: node.children.map((e, i) => pptxObjectId(slide, e, path + '.' + i)) }
            : {}),
          ...(node.type === 'chart'
            ? {
                chart: {
                  type: node.chartType,
                  ...(node.title ? { title: node.title } : {}),
                  series: node.series.slice(0, 25).map((s) => ({
                    ...s,
                    values: s.values.slice(0, 100),
                    ...(s.categories ? { categories: s.categories.slice(0, 100) } : {}),
                  })),
                  truncated:
                    node.series.length > 25 || node.series.some((s) => s.values.length > 100),
                },
              }
            : {}),
          ...(node.type === 'table'
            ? { table: { rows: node.rows.length, columns: node.rows[0]?.length ?? 0 } }
            : {}),
          ...(node.editing?.connector
            ? {
                connector: {
                  ...(node.editing.connector.start
                    ? { start: slideId + '/o' + node.editing.connector.start.shapeId }
                    : {}),
                  ...(node.editing.connector.end
                    ? { end: slideId + '/o' + node.editing.connector.end.shapeId }
                    : {}),
                },
              }
            : {}),
          ...(node.type === 'shape' && node.geometry.preset
            ? { preset: node.geometry.preset }
            : {}),
          ...(node.type === 'shape' && node.fill
            ? { fill: node.fill.type === 'solid' ? node.fill.color.value : node.fill.type }
            : {}),
          ...(node.type === 'shape' && node.line?.color ? { stroke: node.line.color.value } : {}),
          text: [node.name, label].filter(Boolean).join(' · '),
          bounds: { x, y, width, height },
          editable: own && !(locks?.noMove && locks?.noResize),
        },
      });
      const paragraphs = (values: TextParagraph[], cell?: { row: number; column: number }) =>
        values.forEach((p, idx) => {
          let offset = 0;
          const cellId = cell ? '/r' + (cell.row + 1) + 'c' + (cell.column + 1) : '';
          const tc = cell && node.type === 'table' ? node.rows[cell.row]?.[cell.column] : undefined;
          add({
            node,
            path,
            paragraph: { index: idx, ...cell },
            block: {
              id: id + cellId + '/p' + (idx + 1),
              slide: number,
              kind: 'paragraph',
              ...(tc && cell
                ? {
                    cell: {
                      row: cell.row + 1,
                      column: cell.column + 1,
                      rowSpan: tc.rowSpan ?? 1,
                      columnSpan: tc.colSpan ?? 1,
                      ...(tc.fill?.type === 'solid' ? { fill: tc.fill.color.value } : {}),
                      ...(tc.verticalAlignment ? { vertical: tc.verticalAlignment } : {}),
                    },
                  }
                : {}),
              style: {
                align: p.alignment,
                bullet: !!p.bullet,
                level: p.level ?? 0,
                runs: p.runs.map((run) => {
                  const { bold, italic, underline, strike, fontFamily, fontSizePt, color } = run;
                  const start = offset;
                  offset += run.text.length;
                  return {
                    ...(run.hyperlink ? { hyperlink: run.hyperlink } : {}),
                    start,
                    length: run.text.length,
                    ...(bold !== undefined ? { bold } : {}),
                    ...(italic !== undefined ? { italic } : {}),
                    ...(underline !== undefined ? { underline } : {}),
                    ...(strike !== undefined ? { strike } : {}),
                    ...(fontFamily ? { fontFamily } : {}),
                    ...(fontSizePt ? { fontSizePt } : {}),
                    ...(color ? { color: color.value } : {}),
                    ...(run.highlight ? { highlight: run.highlight.value } : {}),
                  };
                }),
              },
              text: p.runs.map((r) => r.text).join(''),
              editable: own && !locks?.noTextEdit && !p.runs.some((run) => run.math || run.field),
            },
          });
        });
      if (node.type === 'shape') paragraphs(node.paragraphs ?? []);
      if (node.type === 'table')
        node.rows.forEach((row, r) =>
          row.forEach((cell, c) => {
            if (!cell.merge?.horizontal && !cell.merge?.vertical)
              paragraphs(cell.paragraphs, { row: r, column: c });
          }),
        );
      if (node.type === 'group')
        node.children.forEach((n, j) => visit(n, path + '.' + j, !own || !!locks?.noDrilldown));
    };
    slide.nodes.forEach((node, j) => visit(node, String(j), false));
    slide.notes?.forEach((note, n) =>
      add({
        block: {
          id: slideId + '/note' + (n + 1),
          slide: number,
          kind: 'note',
          text: note.text,
          editable: writable && !!slide.sourcePart,
        },
      }),
    );
  });
  indexes.set(model, index);
  return index;
}

export interface PptxReadOptions {
  slide?: number;
  outline?: boolean;
  formatting?: boolean;
  from?: string;
  limit?: number;
}

export function readPptx(model: PresentationDocument, options: PptxReadOptions = {}) {
  const { slide, outline, from = '0:0', limit = 24000 } = options;
  if (slide !== undefined && (!Number.isInteger(slide) || slide < 1 || slide > model.slides.length))
    throw new Error('Slide number out of range.');
  if (!Number.isSafeInteger(limit) || limit < 1 || limit > 100000)
    throw new Error('Invalid read limit.');
  if (!/^\d+:\d+$/.test(from)) throw new Error('Invalid read cursor.');
  const entries = [...indexPptxBlocks(model).values()].filter(
    ({ block }) =>
      (slide === undefined || slide === block.slide) && (!outline || block.kind === 'slide'),
  );
  const blocks: PptxBlock[] = [];
  let [row, offset] = from.split(':').map(Number) as [number, number];
  if (row > entries.length || offset > (entries[row]?.block.text.length ?? 0))
    throw new Error('Invalid read cursor.');
  let left = limit;
  while (row < entries.length && left > 0 && blocks.length < 100) {
    const block = entries[row]!.block;
    const text = block.text.slice(offset, offset + left);
    const { style, ...content } = block;
    blocks.push({
      ...content,
      text,
      ...(style && options.formatting !== false
        ? {
            style: {
              ...style,
              runs: style.runs
                .filter(
                  (run) => run.start < offset + text.length && run.start + run.length > offset,
                )
                .slice(0, 100),
            },
          }
        : {}),
    });
    offset += text.length;
    left -= Math.max(1, text.length);
    if (offset === block.text.length) {
      row++;
      offset = 0;
    }
  }
  const current = slide ? model.slides[slide - 1] : undefined;
  const layout = current && model.layouts.find((l) => l.id === current.layoutId);
  const master = current && model.masters.find((m) => m.id === current.masterId);
  const theme = master && model.themes.find((t) => t.id === master.themeId);
  const placeholders = (nodes: SlideNode[]) =>
    nodes.flatMap((node) =>
      node.type === 'shape' && node.placeholderType && node.sourceId
        ? [
            {
              placeholder: Number(node.sourceId),
              type: node.placeholderType,
              name: node.name,
              bounds: node.transform,
            },
          ]
        : [],
    );
  return {
    ...(current && !outline
      ? {
          ...(current.comments?.length
            ? {
                comments: current.comments
                  .slice(0, 50)
                  .map((c) => ({ author: c.author, text: c.text, id: c.id })),
              }
            : {}),
          design: {
            layouts: model.layouts
              .slice(0, 100)
              .map((l) => ({ id: l.id, name: l.name, masterId: l.masterId })),
            layoutPlaceholders: placeholders(layout?.nodes ?? []),
            masterPlaceholders: placeholders(master?.nodes ?? []),
            ...(theme
              ? {
                  theme: {
                    name: theme.name,
                    colors: theme.colors,
                    majorFont: theme.majorFonts?.latin,
                    minorFont: theme.minorFonts?.latin,
                  },
                }
              : {}),
          },
        }
      : {}),
    size: model.size,
    totalSlides: model.slides.length,
    blocks,
    next: row < entries.length ? row + ':' + offset : null,
  };
}

export function findInPptx(model: PresentationDocument, query: string, caseSensitive = false) {
  if (!query) throw new Error('Enter text to find.');
  const matches: Array<{ block: string; slide: number; snippet: string }> = [];
  const needle = caseSensitive ? query : query.toLowerCase();
  let total = 0;
  for (const { block } of indexPptxBlocks(model).values()) {
    const offset = (caseSensitive ? block.text : block.text.toLowerCase()).indexOf(needle);
    if (offset < 0) continue;
    total++;
    if (matches.length < 100)
      matches.push({
        block: block.id,
        slide: block.slide,
        snippet: block.text.slice(Math.max(0, offset - 40), offset + 160),
      });
  }
  return { total, matches };
}
