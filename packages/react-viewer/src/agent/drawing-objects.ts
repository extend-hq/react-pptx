import type { Element } from '@xmldom/xmldom';
import type { PptxNativeOp } from './native-ops';
import {
  DeckXml,
  add,
  attrs,
  checkLocks,
  child,
  drop,
  ensure,
  need,
  nonvisual,
  rgb,
  transform,
} from './deck-xml';
import { setFill } from './format';

function xfrm(e: Element) {
  return need(
    e.localName === 'graphicFrame' ? e : need(e, e.localName === 'grpSp' ? 'grpSpPr' : 'spPr'),
    'xfrm',
  );
}
function isTransformed(x: Element) {
  return (
    !!Number(x.getAttribute('rot')) ||
    ['flipH', 'flipV'].some((k) => ['true', '1'].includes(x.getAttribute(k) ?? ''))
  );
}
export function group(
  d: DeckXml,
  op: Extract<PptxNativeOp, { op: 'groupObjects' | 'ungroupObjects' }>,
) {
  if (op.op === 'groupObjects') {
    if (
      op.blocks.length < 2 ||
      op.blocks.length > 100 ||
      new Set(op.blocks).size !== op.blocks.length
    )
      throw new Error('Choose 2–100 distinct objects.');
    const elements = op.blocks.map((id) => d.object(id, 'noGrp', 'noGrouping', 'noMove'));
    const ordered = Array.from(d.tree.children).filter((e) => elements.includes(e));
    if (
      ordered.length !== elements.length ||
      ordered.some((e) => e.getElementsByTagNameNS('*', 'ph').length)
    )
      throw new Error('Choose top-level non-placeholder objects.');
    const rects = op.blocks.map((id) => d.entries.get(id)!.node!.transform);
    const x = Math.min(...rects.map((b) => b.x)),
      y = Math.min(...rects.map((b) => b.y));
    const width = Math.max(...rects.map((b) => b.x + b.width)) - x,
      height = Math.max(...rects.map((b) => b.y + b.height)) - y;
    const id = d.nextId();
    const e = add(d.tree, 'p:grpSp');
    d.tree.insertBefore(e, ordered.at(-1)!);
    nonvisual(e, 'GrpSp', id, op.name ?? 'Group ' + id);
    const t = transform(add(e, 'p:grpSpPr'), { x, y, width, height });
    add(t, 'a:chOff', { x, y });
    add(t, 'a:chExt', { cx: width, cy: height });
    for (const el of ordered) {
      xfrm(el);
      e.appendChild(el);
    }
    d.report(
      (op.name ?? 'Group') + ' · ' + op.blocks.map((k) => d.entries.get(k)!.block.text).join(', '),
    );
    return;
  }
  const group = d.object(op.block, 'noUngrp', 'noUngrouping', 'noDrilldown');
  if (group.parentElement !== d.tree || group.localName !== 'grpSp')
    throw new Error('Choose a top-level group.');
  const id = d.entries.get(op.block)!.node!.sourceId;
  if (
    Array.from(d.root.getElementsByTagNameNS('*', '*')).some(
      (e) =>
        e.getAttribute('spid') === id ||
        (['stCxn', 'endCxn'].includes(e.localName!) && e.getAttribute('id') === id),
    )
  )
    throw new Error('The group is referenced.');
  if (group.children[0]?.getElementsByTagNameNS('*', 'hlinkClick').length)
    throw new Error('Remove the group hyperlink first.');
  const t = xfrm(group);
  if (isTransformed(t) || Array.from(need(group, 'grpSpPr').children).some((el) => el !== t))
    throw new Error('Unsupported rotated, flipped or styled group.');
  const nodes = Array.from(group.children).slice(2);
  for (const e of nodes) {
    checkLocks(e, 'noMove', 'noResize');
    const z = xfrm(e);
    for (const axis of ['x', 'y']) {
      const size = 'c' + axis;
      const value = (el: Element, key: string, attr: string) =>
        Number(need(el, key).getAttribute(attr));
      const scale = value(t, 'ext', size) / value(t, 'chExt', size);
      if (!Number.isFinite(scale) || scale <= 0 || (scale !== 1 && isTransformed(z)))
        throw new Error('Unsupported group transformation.');
      const offset =
        value(t, 'off', axis) + (value(z, 'off', axis) - value(t, 'chOff', axis)) * scale;
      attrs(need(z, 'off'), { [axis]: Math.round(offset) });
      attrs(need(z, 'ext'), { [size]: Math.round(value(z, 'ext', size) * scale) });
    }
    d.tree.insertBefore(e, group);
  }
  drop(group);
  d.report(nodes.length + ' objects');
}

export function connector(
  d: DeckXml,
  op: Extract<PptxNativeOp, { op: 'addConnector' | 'setConnector' }>,
) {
  if (op.blocks.length !== 2 || op.blocks[0] === op.blocks[1])
    throw new Error('Choose two different shapes.');
  const endpoints = op.blocks.map((block, i) => {
    const shape = d.object(block);
    const node = d.entries.get(block)!.node!;
    if (
      shape.parentElement !== d.tree ||
      shape.localName !== 'sp' ||
      node.transform.rotation ||
      node.transform.flipHorizontal ||
      node.transform.flipVertical
    )
      throw new Error('Choose two unrotated top-level shapes.');
    const { x, y, width, height } = node.transform;
    const site = (i ? op.endSite : op.startSite) ?? (i ? 1 : 3);
    const point = [
      [x + width / 2, y],
      [x, y + height / 2],
      [x + width / 2, y + height],
      [x + width, y + height / 2],
    ][site];
    if (!point) throw new Error('Connection site out of range.');
    return { id: node.sourceId!, site, x: Math.round(point[0]!), y: Math.round(point[1]!) };
  });
  const a = endpoints[0]!,
    b = endpoints[1]!;
  let line: Element, props: Element, nv: Element;
  if (op.op === 'addConnector') {
    const id = d.nextId();
    line = add(d.tree, 'p:cxnSp');
    nv = nonvisual(line, 'CxnSp', id, 'Connector ' + id);
    props = add(line, 'p:spPr');
  } else {
    line = d.object(
      op.block,
      'noMove',
      'noResize',
      'noEditPoints',
      ...(op.arrow !== undefined ? ['noChangeArrowheads'] : []),
    );
    if (line.localName !== 'cxnSp' || line.parentElement !== d.tree)
      throw new Error('Choose a top-level connector.');
    nv = need(need(line, 'nvCxnSpPr'), 'cNvCxnSpPr');
    props = need(line, 'spPr');
    if (child(props, 'custGeom')) throw new Error('Unsupported connector geometry.');
  }
  const geometry = child(props, 'prstGeom');
  for (const key of ['stCxn', 'endCxn']) drop(child(nv, key));
  add(nv, 'a:stCxn', { id: a.id, idx: a.site });
  add(nv, 'a:endCxn', { id: b.id, idx: b.site });
  const t = ensure(props, 'a:xfrm', ['prstGeom', 'ln', 'extLst']);
  attrs(t, { flipH: Number(a.x > b.x), flipV: Number(a.y > b.y), rot: 0 });
  attrs(ensure(t, 'a:off', ['ext']), { x: Math.min(a.x, b.x), y: Math.min(a.y, b.y) });
  attrs(ensure(t, 'a:ext'), { cx: Math.abs(a.x - b.x), cy: Math.abs(a.y - b.y) });
  if (!geometry || op.connector) {
    drop(geometry);
    add(
      add(
        props,
        'a:prstGeom',
        {
          prst: { straight: 'line', elbow: 'bentConnector3', curved: 'curvedConnector3' }[
            op.connector ?? 'straight'
          ],
        },
        ['noFill', 'solidFill', 'ln', 'effectLst', 'extLst'],
      ),
      'a:avLst',
    );
  }
  const ln = ensure(props, 'a:ln', ['effectLst', 'extLst']);
  if (op.stroke || op.op === 'addConnector') setFill(ln, rgb(op.stroke ?? '333333'));
  if (op.arrow !== undefined)
    attrs(ensure(ln, 'a:tailEnd'), { type: op.arrow ? 'triangle' : 'none' });
  d.report(op.blocks.map((id) => d.entries.get(id)!.block.text).join(' → '));
}
