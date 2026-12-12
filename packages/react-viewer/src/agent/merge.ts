import { XMLSerializer, type Element } from '@xmldom/xmldom';
import { strFromU8, strToU8 } from 'fflate/browser';
import { pack, unpack } from './package-edit';
import { internalTargets, parseXml, PRESENTATION } from './slide-order';

function conflict(): never {
  throw new Error(
    'The presentation changed in the same place. Resolve any conflicting pending edits before trying again.',
  );
}
function equal(a?: Uint8Array, b?: Uint8Array) {
  return a === b || !!(a && b && a.length === b.length && a.every((v, i) => v === b[i]));
}
const serializer = new XMLSerializer();
const xml = (node: Element) => serializer.serializeToString(node);
const attrs = (node: Element) =>
  JSON.stringify(Array.from(node.attributes).map((a) => [a.name, a.value]));
function children(parent: Element) {
  const entries = new Map<string, Element>();
  const positions = new Map<string, number>();
  for (const child of Array.from(parent.children)) {
    const type = child.tagName;
    const pos = positions.get(type) ?? 0;
    positions.set(type, pos + 1);
    let identity = child.getAttribute('Id') || child.getAttribute('PartName');
    if (child.localName === 'sldId') identity = child.getAttribute('id');
    if (['spTree', 'grpSp'].includes(parent.localName ?? '')) {
      const props = child.getElementsByTagNameNS(PRESENTATION, 'cNvPr')[0];
      if (props) identity = props.getAttribute('id');
    }
    const key = type + '/' + (identity ? 'id:' + identity : pos);
    if (entries.has(key)) conflict();
    entries.set(key, child);
  }
  return entries;
}

// Only recurse through containers whose children can be matched unambiguously.
const containers = new Set([
  'sld',
  'notes',
  'cSld',
  'spTree',
  'grpSp',
  'sp',
  'graphicFrame',
  'graphic',
  'graphicData',
  'tbl',
  'tr',
  'tc',
  'txBody',
  'presentation',
  'Relationships',
  'Types',
  'sldIdLst',
]);
function mergeElement(base: Element, desired: Element, current: Element): void {
  if (xml(base) === xml(desired)) return;
  if (xml(base) === xml(current)) {
    current.parentNode!.replaceChild(current.ownerDocument!.importNode(desired, true), current);
    return;
  }
  if (
    !containers.has(base.localName ?? '') ||
    attrs(base) !== attrs(desired) ||
    base.tagName !== current.tagName ||
    base.tagName !== desired.tagName
  )
    conflict();
  const shapeIds = (el: Element) =>
    Array.from(el.getElementsByTagNameNS(PRESENTATION, 'cNvPr'), (node) => node.getAttribute('id'));
  const slideShapes =
    base.localName === 'sld' ? new Set([...shapeIds(base), ...shapeIds(current)]) : undefined;
  const from = children(base),
    to = children(desired),
    live = children(current);
  const common = (map: Map<string, Element>) =>
    JSON.stringify([...map.keys()].filter((k) => from.has(k) && to.has(k)));
  if (common(from) !== common(to)) conflict();
  if (
    ['txBody', 'tbl', 'tr'].includes(base.localName ?? '') &&
    (from.size !== to.size || from.size !== live.size)
  )
    conflict();
  for (const [key, old] of from) {
    const replacement = to.get(key),
      existing = live.get(key);
    if (replacement && xml(old) === xml(replacement)) continue;
    if (!existing) conflict();
    if (replacement) mergeElement(old, replacement, existing);
    else {
      if (xml(old) !== xml(existing)) conflict();
      current.removeChild(existing);
    }
  }
  let next: Element | null = null;
  for (const [key, node] of [...to].reverse()) {
    const existing = live.get(key);
    if (from.has(key)) {
      if (existing?.parentNode === current) next = existing;
      continue;
    }
    if (existing) conflict();
    const copy = current.ownerDocument!.importNode(node, true) as Element;
    current.insertBefore(copy, next);
    next = copy;
  }
  if (slideShapes) {
    for (const id of shapeIds(current)) slideShapes.delete(id);
    if (slideShapes.size)
      for (const node of current.getElementsByTagNameNS('*', '*')) {
        const ref = ['stCxn', 'endCxn'].includes(node.localName ?? '')
          ? node.getAttribute('id')
          : node.getAttribute('spid');
        if (ref && slideShapes.has(ref)) conflict();
      }
  }
  if (
    current.localName === 'sldIdLst' &&
    !current.getElementsByTagNameNS(PRESENTATION, 'sldId').length
  )
    conflict();
}

// Apply just the changes from base to desired, preserving independent edits in the live deck.
export async function mergePackages(
  base: Uint8Array,
  desired: Uint8Array,
  current: Uint8Array,
  signal?: AbortSignal,
) {
  const from = await unpack(base),
    to = await unpack(desired),
    live = await unpack(current);
  for (const name of new Set([...Object.keys(from), ...Object.keys(to)])) {
    signal?.throwIfAborted();
    const a = from[name],
      b = to[name],
      c = live[name];
    if (equal(a, b)) continue;
    if (equal(a, c)) {
      if (b) live[name] = b;
      else delete live[name];
    } else {
      if (!a || !b || !c || !/(\.xml|\.rels)$/.test(name)) conflict();
      const original = parseXml(strFromU8(a)),
        target = parseXml(strFromU8(b)),
        latest = parseXml(strFromU8(c));
      mergeElement(original.documentElement!, target.documentElement!, latest.documentElement!);
      live[name] = strToU8(serializer.serializeToString(latest));
    }
  }
  const removed = new Set(Object.keys(from).filter((part) => !live[part]));
  if (removed.size) {
    for (const [path, bytes] of Object.entries(live)) {
      signal?.throwIfAborted();
      if (!path.endsWith('.rels')) continue;
      for (const target of internalTargets(path, parseXml(strFromU8(bytes)))) {
        if (removed.has(target)) conflict();
      }
    }
  }
  return pack(live);
}
