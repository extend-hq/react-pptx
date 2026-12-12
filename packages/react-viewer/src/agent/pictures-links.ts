import type { Element } from '@xmldom/xmldom';
import { DRAWING, officeRel, targetOf } from './slide-order';
import {
  DeckXml,
  add,
  attrs,
  child,
  desc,
  drop,
  ensure,
  identify,
  need,
  nonvisual,
  transform,
} from './deck-xml';
import { locateQuote, textValue } from './ops';
import { formatText } from './format';
import type { PptxNativeOp } from './native-ops';

function imagePart(d: DeckXml, source?: string, data?: string) {
  if (!!source === !!data) throw new Error('Supply image data or a single sourceBlock.');
  if (source) {
    const node = d.entries.get(source)?.node;
    if (node?.type !== 'image' || !node.sourcePart || !node.sourceId || node.model3d || node.ink)
      throw new Error('Choose an embedded picture.');
    const pic = identify(d.inspect(node.sourcePart).documentElement!, node.sourceId);
    const id = desc(pic, 'blip').getAttributeNS(officeRel, 'embed');
    const path = targetOf(node.sourcePart, d.ref(node.sourcePart, id ?? '', 'image'));
    if (!d.parts[path]) throw new Error('Image asset not found.');
    return path;
  }
  const b64 = data!.replace(/^data:image\/(png|jpeg|gif);base64,/i, '');
  if (b64.length > 28_000_000) throw new Error('Image exceeds the size limit.');
  const raw = atob(b64);
  const type =
    raw.startsWith('\x89PNG\r\n\x1a\n') && raw.slice(12, 16) === 'IHDR' && raw.includes('IEND')
      ? 'png'
      : raw.startsWith('\xff\xd8\xff') && raw.includes('\xff\xd9')
        ? 'jpeg'
        : /^GIF8[79]a/.test(raw) && raw.length > 13
          ? 'gif'
          : null;
  if (!type) throw new Error('Unsupported image. Supply a PNG, JPEG or GIF.');
  return d.create(
    'ppt/media/image',
    '.' + type,
    'image/' + type,
    Uint8Array.from(raw, (c) => c.charCodeAt(0)),
  );
}
export function picture(
  d: DeckXml,
  op: Extract<PptxNativeOp, { op: 'addImage' | 'replaceImage' | 'cropImage' }>,
) {
  let pic: Element, fill: Element, blip: Element;
  if (op.op === 'addImage') {
    const id = d.nextId();
    pic = add(d.tree, 'p:pic');
    nonvisual(pic, 'Pic', id, 'Picture ' + id);
    fill = add(pic, 'p:blipFill');
    blip = add(fill, 'a:blip');
    add(add(fill, 'a:stretch'), 'a:fillRect');
    const props = add(pic, 'p:spPr');
    transform(props, op.bounds);
    add(add(props, 'a:prstGeom', { prst: 'rect' }), 'a:avLst');
  } else {
    const node = d.entries.get(op.block)?.node;
    if (node?.type !== 'image' || node.model3d || node.ink) throw new Error('Choose a picture.');
    pic = d.object(op.block, ...(op.crop ? ['noCrop'] : []));
    fill = need(pic, 'blipFill');
    blip = need(fill, 'blip');
  }
  if (op.op !== 'cropImage') {
    const previous = blip.getAttributeNS(officeRel, 'embed'),
      linked = blip.getAttributeNS(officeRel, 'link');
    const path = imagePart(d, op.sourceBlock, op.data);
    attrs(blip, { 'r:embed': d.link('image', path) });
    blip.removeAttributeNS(officeRel, 'link');
    for (const ext of Array.from(blip.getElementsByTagNameNS(DRAWING, 'ext')))
      if (ext.getElementsByTagNameNS('*', 'svgBlip').length) drop(ext);
    d.removeUnused(previous);
    d.removeUnused(linked);
    if (op.altText !== undefined)
      attrs(need(need(pic, 'nvPicPr'), 'cNvPr'), { descr: textValue(op.altText) });
    d.report((op.altText || 'Picture') + ' · ' + d.parts[path]!.length + ' bytes');
  }
  if (op.crop) {
    const { left = 0, top = 0, right = 0, bottom = 0 } = op.crop;
    const [l, t, r, b] = [left, top, right, bottom].map((x) => Math.round(x * 100000)) as [
      number,
      number,
      number,
      number,
    ];
    if (
      ![left, top, right, bottom].every((n) => Number.isFinite(n) && n >= 0 && n < 1) ||
      l + r >= 100000 ||
      t + b >= 100000
    )
      throw new Error('Crop edges must leave a visible picture.');
    attrs(ensure(fill, 'a:srcRect', ['tile', 'stretch', 'extLst']), { l, t, r, b });
    d.report(d.change.after + ' · ' + JSON.stringify(op.crop));
  }
}

export function hyperlink(d: DeckXml, op: Extract<PptxNativeOp, { op: 'setHyperlink' }>) {
  if (
    Number(op.remove === true) +
      Number(op.targetSlide !== undefined) +
      Number(op.url !== undefined) !==
    1
  )
    throw new Error('Choose one hyperlink action.');
  const entry = d.entries.get(op.block)!;
  const obj = d.object(op.block, ...(entry.paragraph ? ['noTextEdit'] : []));
  let id: string | undefined;
  if (op.url !== undefined) {
    if (!/^(https?:\/\/|mailto:)/i.test(op.url) || /[\u0000-\u0020]/.test(op.url))
      throw new Error('Expected an HTTP, HTTPS or mailto link.');
    const url = new URL(op.url);
    if (url.username || url.password) throw new Error('Unsupported URL credentials.');
    id = d.external(url.href);
  } else if (op.targetSlide !== undefined) {
    const dest = d.patch.model.slides[op.targetSlide - 1]?.sourcePart;
    if (!dest) throw new Error('Target slide out of range.');
    id = d.link('slide', dest);
  }
  const old = new Set<string>();
  const update = (props: Element) => {
    const link = child(props, 'hlinkClick');
    if (link) {
      old.add(link.getAttributeNS(officeRel, 'id') ?? '');
      drop(link);
    }
    if (id)
      add(
        props,
        'a:hlinkClick',
        { 'r:id': id, ...(op.targetSlide ? { action: 'ppaction://hlinksldjump' } : {}) },
        ['hlinkHover', 'hlinkMouseOver', 'rtl', 'extLst'],
      );
  };
  const para = entry.paragraph;
  if (para) {
    const body =
      para.row === undefined
        ? need(obj, 'txBody')
        : desc(obj, 'tbl')
            .getElementsByTagNameNS(DRAWING, 'tr')
            [para.row]?.getElementsByTagNameNS(DRAWING, 'tc')
            [para.column!]?.getElementsByTagNameNS(DRAWING, 'txBody')[0];
    const p = body && Array.from(body.children).filter((e) => e.localName === 'p')[para.index];
    if (!p || !entry.block.text || p.getElementsByTagNameNS(DRAWING, 'fld').length)
      throw new Error('Choose editable text.');
    const text = Array.from(p.children)
      .map((e) => (e.localName === 'br' ? '\n' : (child(e, 't')?.textContent ?? '')))
      .join('');
    if (text !== entry.block.text) throw new Error('The paragraph changed. Read it again.');
    formatText(
      p,
      {},
      op.find === undefined ? undefined : locateQuote(text, op.find, op.occurrence),
      update,
    );
  } else {
    if (op.find !== undefined) throw new Error('Choose a paragraph to link a quote.');
    update(need(obj.children[0]!, 'cNvPr'));
  }
  for (const previous of old) d.removeUnused(previous);
  d.report(op.url ?? (op.targetSlide ? 'Slide ' + op.targetSlide : 'Remove hyperlink'));
}
