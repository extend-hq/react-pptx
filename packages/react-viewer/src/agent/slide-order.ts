import { DOMParser, type Document } from '@xmldom/xmldom';
import { strFromU8 } from 'fflate/browser';

const presentation = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const officeRel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const packageRel = 'http://schemas.openxmlformats.org/package/2006/relationships';
const contentTypes = 'http://schemas.openxmlformats.org/package/2006/content-types';

export type SlideOrderPatch =
  { order: 'move'; slide: number; to: number } | { order: 'append'; layoutFrom: string };

export function parseXml(source: string) {
  return new DOMParser({
    onError(level, message) {
      if (level !== 'warning') throw new Error(message);
    },
  }).parseFromString(source, 'application/xml');
}

export function patchSlideOrder(
  parts: Record<string, Uint8Array>,
  documents: Map<string, Document>,
  edit: SlideOrderPatch,
) {
  const read = (name: string) => {
    const cached = documents.get(name);
    if (cached) return cached;
    if (!parts[name]) throw new Error('The presentation relationship could not be resolved.');
    return parseXml(strFromU8(parts[name]));
  };
  const relPart = (part: string) => part.replace(/(^|\/)([^/]+)$/, '$1_rels/$2.rels');
  const resolvePart = (from: string, target: string) => {
    const url = new URL(target, 'https://package.invalid/' + from);
    if (url.origin !== 'https://package.invalid' || url.search || url.hash)
      throw new Error('Invalid package relationship.');
    return decodeURIComponent(url.pathname.slice(1));
  };
  const relatedPart = (from: string, rels: Document, type: string) => {
    const rel = Array.from(rels.getElementsByTagNameNS(packageRel, 'Relationship')).find(
      (r) =>
        r.getAttribute('Type') === officeRel + '/' + type &&
        r.getAttribute('TargetMode') !== 'External',
    );
    if (!rel?.getAttribute('Target'))
      throw new Error('The package is missing a required relationship.');
    return resolvePart(from, rel.getAttribute('Target')!);
  };
  const main = relatedPart('', read('_rels/.rels'), 'officeDocument');
  const doc = read(main);
  const list = doc.getElementsByTagNameNS(presentation, 'sldIdLst')[0];
  if (!list) throw new Error('The presentation has no slide list.');
  const slides = Array.from(list.children).filter(
    (el) => el.namespaceURI === presentation && el.localName === 'sldId',
  );
  if (edit.order === 'move') {
    const moving = slides[edit.slide - 1];
    const target = slides[edit.to - 1];
    if (!moving || !target) throw new Error('Slide number out of range.');
    if (moving !== target)
      list.insertBefore(moving, edit.slide < edit.to ? target.nextSibling : target);
  } else {
    const layout = relatedPart(edit.layoutFrom, read(relPart(edit.layoutFrom)), 'slideLayout');
    if (!parts[layout]) throw new Error('The slide layout is missing.');
    const relName = relPart(main);
    const rels = read(relName);
    const types = read('[Content_Types].xml');
    const ids = new Set(
      Array.from(rels.getElementsByTagNameNS(packageRel, 'Relationship')).map((r) =>
        r.getAttribute('Id'),
      ),
    );
    let i = 1;
    while (ids.has('rId' + i)) i++;
    const id = 'rId' + i;
    const folder = edit.layoutFrom.slice(0, edit.layoutFrom.lastIndexOf('/') + 1);
    let n = slides.length + 1;
    let part = folder + 'slide' + n + '.xml';
    while (parts[part] || parts[relPart(part)] || documents.has(part))
      part = folder + 'slide' + ++n + '.xml';

    const addRel = (xml: Document, rid: string, type: string, target: string) => {
      const r = xml.createElementNS(packageRel, 'Relationship');
      r.setAttribute('Id', rid);
      r.setAttribute('Type', officeRel + '/' + type);
      r.setAttribute('Target', '/' + target.split('/').map(encodeURIComponent).join('/'));
      xml.documentElement!.appendChild(r);
    };
    const blank = parseXml(
      '<p:sld xmlns:p="' +
        presentation +
        '" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>',
    );
    const slideRels = parseXml('<Relationships xmlns="' + packageRel + '"/>');
    addRel(slideRels, 'rId1', 'slideLayout', layout);
    addRel(rels, id, 'slide', part);
    const entry = doc.createElementNS(presentation, 'p:sldId');
    const numericId =
      slides.reduce((max, el) => Math.max(max, Number(el.getAttribute('id')) || 0), 255) + 1;
    if (numericId >= 2147483648) throw new Error('Slide id limit reached.');
    entry.setAttribute('id', String(numericId));
    entry.setAttributeNS(officeRel, 'r:id', id);
    list.appendChild(entry);
    const override = types.createElementNS(contentTypes, 'Override');
    override.setAttribute('PartName', '/' + part);
    override.setAttribute(
      'ContentType',
      'application/vnd.openxmlformats-officedocument.presentationml.slide+xml',
    );
    types.documentElement!.appendChild(override);
    documents.set(relName, rels);
    documents.set('[Content_Types].xml', types);
    documents.set(part, blank);
    documents.set(relPart(part), slideRels);
  }
  documents.set(main, doc);
}
