import type { Document, Element } from '@xmldom/xmldom';
import { strFromU8 } from 'fflate/browser';
import type { Rect } from '@extend-ai/react-pptx-model';
import {
  DRAWING,
  PRESENTATION,
  officeRel,
  contentTypes,
  parseXml,
  relPart,
  newRels,
  relationships,
  targetOf,
  addRel,
  related,
  absolute,
} from './slide-order';
import { indexPptxBlocks } from './read';
import { color, validBounds, textValue, type PptxChange } from './ops';
import type { NativePatch } from './native-ops';

export const chartNS = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
export const tableNS = 'http://schemas.openxmlformats.org/drawingml/2006/table';
const namespaces: Record<string, string> = { p: PRESENTATION, a: DRAWING, c: chartNS };
export const kids = (e: Element, name: string) =>
  Array.from(e.children).filter((el) => el.localName === name);
export const child = (e: Element, name: string) => kids(e, name)[0];
export function need(e: Element, name: string) {
  const el = child(e, name);
  if (!el) throw new Error('Unsupported structure. Missing ' + name + '.');
  return el;
}
export function desc(e: Element, name: string, ns = DRAWING) {
  const el = e.getElementsByTagNameNS(ns, name)[0];
  if (!el) throw new Error('Missing ' + name + '.');
  return el;
}
export function drop(e?: Element) {
  if (e) e.parentNode?.removeChild(e);
}
export function attrs(e: Element, values: Record<string, string | number>) {
  for (const [k, v] of Object.entries(values)) {
    if (k.startsWith('r:')) e.setAttributeNS(officeRel, k, String(v));
    else e.setAttribute(k, String(v));
  }
  return e;
}
export function insert(parent: Element, el: Element, before: string[] = ['extLst']) {
  parent.insertBefore(
    el,
    Array.from(parent.children).find((c) => before.includes(c.localName!)) ?? null,
  );
  return el;
}
export function add(
  parent: Element,
  q: string,
  values: Record<string, string | number> = {},
  before?: string[],
) {
  const el = parent.ownerDocument!.createElementNS(namespaces[q[0]!]!, q);
  return insert(parent, attrs(el, values), before);
}
export const ensure = (e: Element, q: string, before?: string[]) =>
  child(e, q.slice(2)) ?? add(e, q, {}, before);
export function rgb(s: string, none = false) {
  if (none && s === 'none') return s;
  if (!color(s)) throw new Error('Expected a six-digit RGB color.');
  return s.replace(/^#/, '').toUpperCase();
}
export function transform(e: Element, b: Rect, frame = false) {
  validBounds(b);
  const t = ensure(e, frame ? 'p:xfrm' : 'a:xfrm', [
    'prstGeom',
    'custGeom',
    'solidFill',
    'noFill',
    'ln',
    'extLst',
  ]);
  attrs(ensure(t, 'a:off', ['ext', 'chOff', 'chExt']), { x: b.x, y: b.y });
  attrs(ensure(t, 'a:ext', ['chOff', 'chExt']), { cx: b.width, cy: b.height });
  return t;
}
export function nonvisual(e: Element, kind: string, id: number, name: string) {
  const nv = add(e, 'p:nv' + kind + 'Pr');
  add(nv, 'p:cNvPr', { id, name: textValue(name) });
  const obj = add(nv, 'p:cNv' + kind + 'Pr');
  add(nv, 'p:nvPr');
  return obj;
}
export function identify(root: Element, id: string) {
  const matches = Array.from(root.getElementsByTagNameNS(PRESENTATION, 'cNvPr')).filter(
    (e) => e.getAttribute('id') === id,
  );
  const e = matches.length === 1 && matches[0]?.parentElement?.parentElement;
  if (!e) throw new Error('Object not found or ambiguous.');
  return e;
}
export function checkLocks(e: Element, ...names: string[]) {
  const nv = Array.from(e.children).find((c) => c.localName?.startsWith('nv'));
  for (const el of nv?.getElementsByTagNameNS(DRAWING, '*') ?? []) {
    if (
      el.localName?.endsWith('Locks') &&
      ['noSelect', 'noSelection', ...names].some((n) =>
        ['1', 'true'].includes(el.getAttribute(n) ?? ''),
      )
    )
      throw new Error('This object is locked.');
  }
}

export class DeckXml {
  entries;

  part: string;
  constructor(
    readonly parts: Record<string, Uint8Array>,
    readonly docs: Map<string, Document>,
    readonly patch: NativePatch,
    readonly change: PptxChange,
    readonly minimum: number,
  ) {
    this.entries = indexPptxBlocks(patch.model);
    this.part = patch.part;
  }
  get root() {
    return this.read(this.part).documentElement!;
  }
  inspect(part: string, create = false) {
    const cached = this.docs.get(part);
    if (cached) return cached;
    if (this.parts[part]) return parseXml(strFromU8(this.parts[part]));
    if (create) return newRels();
    throw new Error('Required package part not found.');
  }
  read(part: string, create = false) {
    const doc = this.inspect(part, create);
    this.docs.set(part, doc);
    return doc;
  }
  rels(part = this.part) {
    return this.read(relPart(part), true);
  }
  relation(part: string, type: string) {
    const el = related(this.rels(part), type);
    if (!el) throw new Error('Missing ' + type + ' relationship.');
    return el;
  }
  linked(part: string, type: string) {
    return targetOf(part, related(this.inspect(relPart(part)), type));
  }
  ref(part: string, id: string, type: string) {
    const rel = relationships(this.rels(part)).find(
      (r) => r.getAttribute('Id') === id && r.getAttribute('Type') === officeRel + '/' + type,
    );
    if (!rel) throw new Error('Relationship not found.');
    return rel;
  }
  link(type: string, target: string, from = this.part) {
    return addRel(this.rels(from), type, target);
  }
  external(target: string) {
    const id = this.link('hyperlink', '');
    attrs(this.ref(this.part, id, 'hyperlink'), { TargetMode: 'External', Target: target });
    return id;
  }
  removeUnused(id: string | null) {
    if (id) removeUnusedLinks(this.parts, this.docs, this.part, this.root, new Set([id]));
  }
  create(prefix: string, extension: string, mime: string, bytes: Uint8Array) {
    let n = 1;
    while (this.parts[prefix + n + extension] || this.docs.has(prefix + n + extension)) n++;
    const name = prefix + n + extension;
    this.parts[name] = bytes;
    const types = this.read('[Content_Types].xml').documentElement!;
    const override = types.ownerDocument!.createElementNS(contentTypes, 'Override');
    types.appendChild(attrs(override, { PartName: absolute(name), ContentType: mime }));
    return name;
  }
  get tree() {
    return need(need(this.root, 'cSld'), 'spTree');
  }
  nextId() {
    const id =
      Array.from(this.tree.getElementsByTagNameNS(PRESENTATION, 'cNvPr')).reduce(
        (n, e) => Math.max(n, Number(e.getAttribute('id')) || 0),
        this.minimum,
      ) + 1;
    if (id > 0xffffffff) throw new Error('Object id limit reached.');
    this.change.block += '/o' + id;
    return id;
  }
  frame(bounds: Rect, uri: string, name: string) {
    const id = this.nextId();
    const frame = add(this.tree, 'p:graphicFrame');
    nonvisual(frame, 'GraphicFrame', id, name + ' ' + id);
    transform(frame, bounds, true);
    return add(add(frame, 'a:graphic'), 'a:graphicData', { uri });
  }
  object(block: string, ...locks: string[]) {
    const node = this.entries.get(block)?.node;
    if (!node?.sourceId || node.sourcePart !== this.part) throw new Error('Object not found.');
    const el = identify(this.root, node.sourceId);
    checkLocks(el, ...locks);
    return el;
  }
  report(after: string, before?: string) {
    if (before !== undefined) this.change.before = before;
    this.change.after = after;
  }
}

export function removeUnusedLinks(
  parts: Record<string, Uint8Array>,
  docs: Map<string, Document>,
  part: string,
  root: Element,
  ids: Set<string>,
) {
  for (const el of root.getElementsByTagNameNS('*', '*')) {
    for (const attribute of el.attributes)
      if (attribute.namespaceURI === officeRel) ids.delete(attribute.value);
    if (!ids.size) return;
  }
  const path = relPart(part);
  const rels = docs.get(path) ?? (parts[path] && parseXml(strFromU8(parts[path])));
  if (!rels) return;
  for (const r of relationships(rels)) if (ids.has(r.getAttribute('Id')!)) drop(r);
  docs.set(path, rels);
}
