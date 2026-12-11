import type { NativePatch } from './native-ops';
import { DeckXml, removeUnusedLinks } from './deck-xml';
import { editNative } from './native-edit';
import { strFromU8, strToU8, unzip, zip, unzipSync, zipSync } from 'fflate/browser';
import { XMLSerializer, type Element, type Document } from '@xmldom/xmldom';
import type { ObjectLocks, Rect, SlideNode } from '@extend-ai/react-pptx-model';

import { formatText, formatParagraph, setFill } from './format';
import {
  PptxEditError,
  refusal,
  type PptxOp,
  type PptxTextStyle,
  type PptxNewParagraph,
  type PptxParagraphStyle,
  type PlannedEdit,
} from './ops';
import {
  parseXml,
  patchSlideOrder,
  type SlideOrderPatch,
  DRAWING,
  PRESENTATION,
  officeRel,
} from './slide-order';

export type ObjectEdit = {
  node: SlideNode;
  bounds?: Rect;
  text?: { paragraphs: { text: string; sourceIndex?: number }[]; row?: number; column?: number };
  paragraph?: { index: number; text: string; expectedText?: string; row?: number; column?: number };
};

interface TextAction {
  remove?: boolean;
  split?: number;
  join?: string;
  insert?: { lines: PptxNewParagraph[]; position: 'before' | 'after' };
  textStyle?: PptxTextStyle;
  paragraphStyle?: PptxParagraphStyle;
  range?: { start: number; end: number };
}
type ObjectPatch = ObjectEdit & {
  shapeStyle?: { fill?: string; stroke?: string };
  remove?: boolean;
  paragraph?: TextAction & NonNullable<ObjectEdit['paragraph']>;
};
type NewShape = Extract<PptxOp, { op: 'addTextBox' | 'addShape' }> & { text: string };
export type SlidePatch =
  | NativePatch
  | ObjectPatch
  | SlideOrderPatch
  | {
      part: string;
      addShape: NewShape;
    };

function children(element: Element, namespace: string, name: string) {
  return Array.from(element.children).filter(
    (child) => child.namespaceURI === namespace && child.localName === name,
  );
}

function child(element: Element, namespace: string, name: string) {
  return children(element, namespace, name)[0];
}

function drawingElement(parent: Element, name: string) {
  return parent.ownerDocument!.createElementNS(DRAWING, `a:${name}`);
}

function replaceParagraphText(paragraph: Element, text: string, trim?: 'start' | 'end') {
  const runs = Array.from(paragraph.children).filter(
    (element) =>
      element.namespaceURI === DRAWING && ['r', 'br', 'fld'].includes(element.localName ?? ''),
  );
  const textOf = (element: Element) =>
    element.localName === 'br' ? '\n' : (child(element, DRAWING, 't')?.textContent ?? '');
  const original = runs.map(textOf).join('');
  if (original === text) return;
  let start = 0;
  while (
    trim !== 'start' &&
    start < original.length &&
    start < text.length &&
    original[start] === text[start]
  )
    start++;
  let end = original.length;
  let replacementEnd = text.length;
  while (
    trim !== 'end' &&
    end > start &&
    replacementEnd > start &&
    original[end - 1] === text[replacementEnd - 1]
  ) {
    end--;
    replacementEnd--;
  }

  const before: Element[] = [];
  const after: Element[] = [];
  let style: Element | undefined;
  let offset = 0;
  for (const run of runs) {
    const value = textOf(run);
    const next = offset + value.length;
    if (run.localName !== 'br' && offset <= start) style = child(run, DRAWING, 'rPr');
    const slice = (from: number, to: number) => {
      const clone = run.cloneNode(true) as Element;
      const content = child(clone, DRAWING, 't');
      if (content) content.textContent = value.slice(from, to);
      return clone;
    };
    if (offset < start) before.push(slice(0, Math.min(value.length, start - offset)));
    if (next > end) after.push(slice(Math.max(0, end - offset), value.length));
    offset = next;
  }

  const inserted: Element[] = [];
  text
    .slice(start, replacementEnd)
    .split('\n')
    .forEach((line, index) => {
      if (index) inserted.push(drawingElement(paragraph, 'br'));
      if (!line) return;
      const run = drawingElement(paragraph, 'r');
      if (style) run.appendChild(style.cloneNode(true));
      const content = drawingElement(paragraph, 't');
      content.textContent = line;
      run.appendChild(content);
      inserted.push(run);
    });
  const anchor = runs.length
    ? runs.at(-1)!.nextSibling
    : (child(paragraph, DRAWING, 'endParaRPr') ?? null);
  for (const run of runs) paragraph.removeChild(run);
  for (const run of [...before, ...inserted, ...after]) paragraph.insertBefore(run, anchor);
}

function replaceBounds(object: Element, node: SlideNode, bounds: Rect) {
  if (
    ![bounds.x, bounds.y, bounds.width, bounds.height].every(Number.isFinite) ||
    bounds.width <= 0 ||
    bounds.height <= 0
  )
    throw new Error('Enter a positive width and height.');
  const frame = object.localName === 'graphicFrame';
  const group = object.localName === 'grpSp';
  let properties = frame ? object : child(object, PRESENTATION, group ? 'grpSpPr' : 'spPr');
  if (!properties) throw new Error('This object does not support resizing.');
  const namespace = frame ? PRESENTATION : DRAWING;
  let transform = child(properties, namespace, 'xfrm');
  if (!transform) {
    transform = object.ownerDocument!.createElementNS(namespace, frame ? 'p:xfrm' : 'a:xfrm');
    const anchor = frame ? (child(properties, DRAWING, 'graphic') ?? null) : properties.firstChild;
    properties.insertBefore(transform, anchor);
    if (node.transform.rotation)
      transform.setAttribute('rot', String(Math.round(node.transform.rotation * 60000)));
    if (node.transform.flipHorizontal) transform.setAttribute('flipH', '1');
    if (node.transform.flipVertical) transform.setAttribute('flipV', '1');
  }
  let off = child(transform, DRAWING, 'off');
  let ext = child(transform, DRAWING, 'ext');
  if (!off) {
    off = drawingElement(transform, 'off');
    transform.insertBefore(off, transform.firstChild);
  }
  if (!ext) {
    ext = drawingElement(transform, 'ext');
    transform.insertBefore(ext, off.nextSibling);
  }
  off.setAttribute('x', String(Math.round(bounds.x)));
  off.setAttribute('y', String(Math.round(bounds.y)));
  ext.setAttribute('cx', String(Math.round(bounds.width)));
  ext.setAttribute('cy', String(Math.round(bounds.height)));
  if (group && node.type === 'group') {
    const coordinate = node.childTransform ?? { ...node.transform, x: 0, y: 0 };
    if (!child(transform, DRAWING, 'chOff')) {
      const value = drawingElement(transform, 'chOff');
      value.setAttribute('x', String(coordinate.x));
      value.setAttribute('y', String(coordinate.y));
      transform.appendChild(value);
    }
    if (!child(transform, DRAWING, 'chExt')) {
      const value = drawingElement(transform, 'chExt');
      value.setAttribute('cx', String(coordinate.width));
      value.setAttribute('cy', String(coordinate.height));
      transform.appendChild(value);
    }
  }
  if (node.type === 'table') {
    for (const column of object.getElementsByTagNameNS(DRAWING, 'gridCol')) {
      column.setAttribute(
        'w',
        String(
          Math.round((Number(column.getAttribute('w')) * bounds.width) / node.transform.width),
        ),
      );
    }
    for (const row of object.getElementsByTagNameNS(DRAWING, 'tr')) {
      row.setAttribute(
        'h',
        String(Math.round((Number(row.getAttribute('h')) * bounds.height) / node.transform.height)),
      );
    }
  }
}

function patchObject(xml: Document, edit: ObjectPatch) {
  const { node } = edit;
  const identifiers = Array.from(xml.getElementsByTagNameNS(PRESENTATION, 'cNvPr')).filter(
    (element) => element.getAttribute('id') === node.sourceId,
  );
  const object = identifiers.length === 1 ? identifiers[0]?.parentElement?.parentElement : null;
  if (!object) throw new Error('The original object could not be found.');
  const locks: ObjectLocks = { ...node.editing?.locks };
  const nonVisual = Array.from(object.children).find((element) =>
    element.localName?.startsWith('nv'),
  );
  for (const element of nonVisual?.getElementsByTagNameNS(DRAWING, '*') ?? []) {
    if (!element.localName?.endsWith('Locks')) continue;
    for (const attribute of element.attributes) {
      if (attribute.value === '1' || attribute.value === 'true')
        locks[attribute.localName as keyof ObjectLocks] = true;
    }
  }
  if (locks?.noSelection) throw new Error('This object is locked.');
  if (edit.shapeStyle) {
    const props = child(object, PRESENTATION, 'spPr');
    if (!props) throw new Error('Cannot style this shape.');
    const { fill, stroke } = edit.shapeStyle;
    if (fill) setFill(props, fill);
    if (stroke) {
      const line = child(props, DRAWING, 'ln') ?? drawingElement(props, 'ln');
      if (!line.parentNode)
        props.insertBefore(
          line,
          Array.from(props.children).find((el) =>
            ['effectLst', 'effectDag', 'scene3d', 'sp3d', 'extLst'].includes(el.localName ?? ''),
          ) ?? null,
        );
      setFill(line, stroke);
    }
    return;
  }
  if (edit.remove) {
    if (locks.noMove || locks.noResize || locks.noTextEdit)
      throw new Error('This shape is locked.');
    if (
      !['sp', 'cxnSp', 'pic', 'graphicFrame'].includes(object.localName!) ||
      object.parentElement?.localName !== 'spTree'
    )
      throw new Error('Unsupported shape deletion.');
    if (
      Array.from(xml.getElementsByTagNameNS('*', '*')).some(
        (el) =>
          el.getAttribute('spid') === node.sourceId ||
          (['stCxn', 'endCxn'].includes(el.localName ?? '') &&
            el.getAttribute('id') === node.sourceId),
      )
    )
      throw new Error('This shape is referenced by a connector or animation.');
    const links = new Set<string>();
    for (const el of object.getElementsByTagNameNS('*', '*'))
      for (const attr of el.attributes) if (attr.namespaceURI === officeRel) links.add(attr.value);
    object.parentNode!.removeChild(object);
    return links;
  }
  if (edit.paragraph || edit.text) {
    const textEdit = edit.paragraph ?? edit.text!;
    if (locks?.noTextEdit) throw new Error('Text editing is locked for this object.');
    let body = child(object, PRESENTATION, 'txBody');
    if (node.type === 'table' && textEdit.row !== undefined && textEdit.column !== undefined) {
      const table = object.getElementsByTagNameNS(DRAWING, 'tbl')[0];
      const row = table && children(table, DRAWING, 'tr')[textEdit.row];
      const cell = row && children(row, DRAWING, 'tc')[textEdit.column];
      body = cell && child(cell, DRAWING, 'txBody');
    }
    if (!body) throw new Error('This text cannot be edited.');
    const paragraphs = children(body, DRAWING, 'p');
    if (edit.text) {
      const replacements = (
        edit.text.paragraphs.length ? edit.text.paragraphs : [{ text: '' }]
      ).map(({ text, sourceIndex }, index) => {
        const original = paragraphs[sourceIndex ?? index] ?? paragraphs.at(-1);
        const paragraph = original
          ? (original.cloneNode(true) as Element)
          : drawingElement(body!, 'p');
        replaceParagraphText(paragraph, text.replace(/\r\n?/g, '\n'));
        return paragraph;
      });
      for (const paragraph of paragraphs) body.removeChild(paragraph);
      for (const replacement of replacements) body.appendChild(replacement);
    } else if (edit.paragraph) {
      const paragraph = paragraphs[edit.paragraph.index];
      if (!paragraph) throw new Error('This text cannot be edited.');
      if (edit.paragraph.expectedText !== undefined) {
        const runs = Array.from(paragraph.children).filter(
          (element) =>
            element.namespaceURI === DRAWING &&
            ['r', 'br', 'fld'].includes(element.localName ?? ''),
        );
        const original = runs
          .map((run) =>
            run.localName === 'br' ? '\n' : (child(run, DRAWING, 't')?.textContent ?? ''),
          )
          .join('');
        if (original !== edit.paragraph.expectedText)
          throw new Error('The paragraph changed. Read it again.');
        if (
          Array.from(paragraph.children).some(
            (element) =>
              element.namespaceURI !== DRAWING ||
              !['pPr', 'r', 'br', 'endParaRPr'].includes(element.localName ?? ''),
          )
        ) {
          throw new Error('This paragraph contains protected content.');
        }
      }
      const action = edit.paragraph;
      if (action.split !== undefined) {
        const right = paragraph.cloneNode(true) as Element;
        const source = action.expectedText!;
        replaceParagraphText(paragraph, source.slice(0, action.split), 'end');
        replaceParagraphText(right, source.slice(action.split), 'start');
        body.insertBefore(right, paragraph.nextSibling);
      } else if (action.join !== undefined) {
        const next = paragraphs[action.index + 1];
        if (
          !next ||
          Array.from(next.children).some(
            (c) => !['pPr', 'r', 'br', 'endParaRPr'].includes(c.localName!),
          )
        )
          throw new Error('The next paragraph is protected.');
        const end = child(paragraph, DRAWING, 'endParaRPr');
        if (end) paragraph.removeChild(end);
        const separator = drawingElement(body, 'p');
        replaceParagraphText(separator, action.join);
        for (const item of [...Array.from(separator.children), ...Array.from(next.children)])
          if (item.localName !== 'pPr') paragraph.appendChild(item);
        body.removeChild(next);
      } else if (action.remove) {
        if (paragraphs.length === 1)
          throw new Error('Keep one paragraph in a text body. Clear its text instead.');
        body.removeChild(paragraph);
      } else if (action.insert) {
        const anchor = action.insert.position === 'before' ? paragraph : paragraph.nextSibling;
        for (const line of action.insert.lines) {
          const added = drawingElement(body, 'p');
          const props = child(paragraph, DRAWING, 'pPr');
          if (props) added.appendChild(props.cloneNode(true));
          replaceParagraphText(added, line.text);
          if (line.align) formatParagraph(added, { align: line.align });
          body.insertBefore(added, anchor);
        }
      } else if (action.textStyle) formatText(paragraph, action.textStyle, action.range);
      else if (action.paragraphStyle) formatParagraph(paragraph, action.paragraphStyle);
      else replaceParagraphText(paragraph, action.text.replace(/\r\n?/g, '\n'));
    }
  }
  if (edit.bounds) {
    const b = edit.bounds;
    if (locks?.noMove && (b.x !== node.transform.x || b.y !== node.transform.y))
      throw new Error('This object cannot be moved.');
    if (locks?.noResize && (b.width !== node.transform.width || b.height !== node.transform.height))
      throw new Error('This object cannot be resized.');
    if (
      locks.noChangeAspect &&
      Math.abs(b.width * node.transform.height - b.height * node.transform.width) >
        Math.max(node.transform.width, node.transform.height)
    )
      throw new Error('This object must keep its proportions.');
    replaceBounds(object, node, b);
  }
}

function appendShape(xml: Document, edit: NewShape, minimum: number) {
  const { text, bounds } = edit;
  const isBox = edit.op === 'addTextBox';
  const preset = isBox ? 'rect' : edit.preset;
  const tree = xml.getElementsByTagNameNS(PRESENTATION, 'spTree')[0];
  if (!tree) throw new Error('The slide has no shape tree.');
  const ids = Array.from(xml.getElementsByTagNameNS(PRESENTATION, 'cNvPr'));
  const nextId =
    ids.reduce((max, element) => Math.max(max, Number(element.getAttribute('id')) || 0), minimum) +
    1;
  if (nextId > 0xffffffff) throw new Error('Shape id limit reached.');
  const shape = xml.createElementNS(PRESENTATION, 'p:sp');
  const append = (
    parent: Element,
    namespace: string,
    name: string,
    attrs: Record<string, string> = {},
  ) => {
    const element = xml.createElementNS(namespace, name);
    for (const [key, value] of Object.entries(attrs)) element.setAttribute(key, value);
    parent.appendChild(element);
    return element;
  };
  const nv = append(shape, PRESENTATION, 'p:nvSpPr');
  append(nv, PRESENTATION, 'p:cNvPr', {
    id: String(nextId),
    name: (isBox ? 'Text Box' : preset) + ' ' + nextId,
  });
  append(nv, PRESENTATION, 'p:cNvSpPr', isBox ? { txBox: '1' } : {});
  append(nv, PRESENTATION, 'p:nvPr');
  const props = append(shape, PRESENTATION, 'p:spPr');
  const transform = append(props, DRAWING, 'a:xfrm');
  append(transform, DRAWING, 'a:off', { x: String(bounds.x), y: String(bounds.y) });
  append(transform, DRAWING, 'a:ext', { cx: String(bounds.width), cy: String(bounds.height) });
  append(append(props, DRAWING, 'a:prstGeom', { prst: preset }), DRAWING, 'a:avLst');
  setFill(props, isBox ? 'none' : (edit.fill ?? '4472C4'));
  if (!isBox) setFill(append(props, DRAWING, 'a:ln'), edit.stroke ?? 'none');
  const body = append(shape, PRESENTATION, 'p:txBody');
  append(body, DRAWING, 'a:bodyPr');
  append(body, DRAWING, 'a:lstStyle');
  for (const line of text.replace(/\r\n?/g, '\n').split('\n')) {
    const run = append(append(body, DRAWING, 'a:p'), DRAWING, 'a:r');
    append(run, DRAWING, 'a:t').textContent = line;
    if (edit.style) formatText(run.parentElement!, edit.style);
  }
  tree.insertBefore(shape, child(tree, PRESENTATION, 'extLst') ?? null);
  return nextId;
}

export async function unpack(bytes: Uint8Array) {
  let expanded = 0;
  const options = {
    filter: ({ originalSize }: { originalSize: number }) => {
      expanded += originalSize;
      if (expanded > 512 * 1024 * 1024)
        throw new Error('Presentation exceeds the editing size limit.');
      return true;
    },
  };
  const parts =
    typeof Worker === 'undefined'
      ? unzipSync(bytes, options)
      : await new Promise<Record<string, Uint8Array>>((resolve, reject) => {
          unzip(bytes, options, (error, result) => (error ? reject(error) : resolve(result)));
        });
  return parts;
}
export async function patchPackage(
  bytes: Uint8Array,
  edits: PlannedEdit[],
  ops: readonly PptxOp[] = [],
) {
  const parts = await unpack(bytes);
  const documents = new Map<string, Document>();
  const deletedIds = new Map<string, number>();
  for (const plan of edits) {
    try {
      for (const edit of plan.patches) {
        if ('native' in edit) {
          editNative(
            new DeckXml(parts, documents, edit, plan.change!, deletedIds.get(edit.part) ?? 0),
          );
          continue;
        }
        if ('order' in edit) {
          patchSlideOrder(parts, documents, edit);
          continue;
        }
        const part = 'part' in edit ? edit.part : edit.node.sourcePart;
        if (!part || !parts[part]) throw new Error('The original slide could not be found.');
        let xml = documents.get(part);
        if (!xml) {
          xml = parseXml(strFromU8(parts[part]));
          documents.set(part, xml);
        }
        if ('addShape' in edit) {
          const id = appendShape(xml, edit.addShape, deletedIds.get(part) ?? 0);
          if (plan.change) plan.change.block += '/o' + id;
        } else {
          if (edit.remove)
            deletedIds.set(
              part,
              Math.max(deletedIds.get(part) ?? 0, Number(edit.node.sourceId) || 0),
            );
          const links = patchObject(xml, edit);
          if (links?.size) removeUnusedLinks(parts, documents, part, xml.documentElement!, links);
        }
      }
    } catch (error) {
      if (!ops.length) throw error;
      throw new PptxEditError(refusal(plan.index, ops[plan.index]!, error));
    }
  }
  for (const [part, xml] of documents)
    parts[part] = strToU8(new XMLSerializer().serializeToString(xml));
  return pack(parts);
}
export async function pack(parts: Record<string, Uint8Array>): Promise<Uint8Array> {
  if (typeof Worker === 'undefined') return zipSync(parts, { level: 6 });
  return new Promise((resolve, reject) => {
    zip(parts, { level: 6 }, (error, result) => (error ? reject(error) : resolve(result)));
  });
}
