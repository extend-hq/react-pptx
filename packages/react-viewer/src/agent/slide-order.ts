import { DOMParser, type Document, type Element } from '@xmldom/xmldom';
import { strFromU8 } from 'fflate/browser';

export const PRESENTATION = 'http://schemas.openxmlformats.org/presentationml/2006/main';
export const DRAWING = 'http://schemas.openxmlformats.org/drawingml/2006/main';
export const officeRel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const packageRel = 'http://schemas.openxmlformats.org/package/2006/relationships';
export const contentTypes = 'http://schemas.openxmlformats.org/package/2006/content-types';

export type SlideOrderPatch =
  | { order: 'move'; slide: number; to: number }
  | { order: 'append'; layoutFrom: string }
  | { order: 'delete' | 'duplicate'; slide: number; part: string }
  | { order: 'notes'; part: string; text: string };

export function parseXml(source: string) {
  return new DOMParser({
    onError(level, message) {
      if (level !== 'warning') throw new Error(message);
    },
  }).parseFromString(source, 'application/xml');
}

export const relPart = (part: string) => part.replace(/(^|\/)([^/]+)$/, '$1_rels/$2.rels');
function resolvePart(from: string, target: string) {
  const url = new URL(target, 'https://package.invalid/' + from);
  if (url.origin !== 'https://package.invalid' || url.search || url.hash)
    throw new Error('Invalid package relationship.');
  return decodeURIComponent(url.pathname.slice(1));
}
export const absolute = (target: string) =>
  '/' + target.split('/').map(encodeURIComponent).join('/');
export const newRels = () => parseXml('<Relationships xmlns="' + packageRel + '"/>');
export const relationships = (xml: Document) =>
  Array.from(xml.getElementsByTagNameNS(packageRel, 'Relationship'));
export function related(xml: Document, type: string) {
  return relationships(xml).find(
    (r) =>
      r.getAttribute('Type') === officeRel + '/' + type &&
      r.getAttribute('TargetMode') !== 'External',
  );
}
export function targetOf(from: string, rel?: Element) {
  const target = rel?.getAttribute('Target');
  if (!target || rel?.getAttribute('TargetMode') === 'External')
    throw new Error('Missing internal relationship.');
  return resolvePart(from, target);
}
export function* internalTargets(path: string, xml: Document) {
  const from = path === '_rels/.rels' ? '' : path.replace(/(^|\/)_rels\/([^/]+)\.rels$/, '$1$2');
  for (const r of relationships(xml)) {
    if (r.getAttribute('TargetMode') !== 'External' && r.getAttribute('Target'))
      yield targetOf(from, r);
  }
}
export function addRel(xml: Document, type: string, target: string) {
  const ids = new Set(relationships(xml).map((r) => r.getAttribute('Id')));
  let n = 1;
  while (ids.has('rId' + n)) n++;
  const rel = xml.createElementNS(packageRel, 'Relationship');
  rel.setAttribute('Id', 'rId' + n);
  rel.setAttribute('Type', officeRel + '/' + type);
  rel.setAttribute('Target', absolute(target));
  xml.documentElement!.appendChild(rel);
  return 'rId' + n;
}
const tree =
  '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree>';
function emptySlide(kind: 'sld' | 'notes' | 'notesMaster') {
  const map =
    kind === 'notesMaster'
      ? '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
      : '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>';
  return parseXml(
    '<p:' +
      kind +
      ' xmlns:p="' +
      PRESENTATION +
      '" xmlns:a="' +
      DRAWING +
      '"><p:cSld>' +
      tree +
      '</p:cSld>' +
      map +
      '</p:' +
      kind +
      '>',
  );
}

function setNotes(xml: Document, text: string) {
  const shapes = Array.from(xml.getElementsByTagNameNS(PRESENTATION, 'sp')).filter((shape) => {
    const type = shape.getElementsByTagNameNS(PRESENTATION, 'ph')[0]?.getAttribute('type');
    return (
      !['sldImg', 'sldNum', 'dt', 'hdr', 'ftr'].includes(type ?? '') &&
      (type === 'body' || shape.getElementsByTagNameNS(PRESENTATION, 'txBody').length)
    );
  });
  if (shapes.length > 1) throw new Error('The notes contain multiple text areas.');
  let shape = shapes[0];
  if (!shape) {
    const root = xml.getElementsByTagNameNS(PRESENTATION, 'spTree')[0]!;
    const id =
      1 +
      Array.from(xml.getElementsByTagNameNS(PRESENTATION, 'cNvPr')).reduce(
        (n, x) => Math.max(n, Number(x.getAttribute('id')) || 0),
        1,
      );
    const fragment = parseXml(
      '<p:sp xmlns:p="' +
        PRESENTATION +
        '"><p:nvSpPr><p:cNvPr id="' +
        id +
        '" name="Notes"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>',
    );
    shape = xml.importNode(fragment.documentElement!, true) as Element;
    root.insertBefore(
      shape,
      Array.from(root.children).find((el) => el.localName === 'extLst') ?? null,
    );
  }
  let body = shape.getElementsByTagNameNS(PRESENTATION, 'txBody')[0];
  if (!body) {
    body = xml.createElementNS(PRESENTATION, 'p:txBody');
    body.appendChild(xml.createElementNS(DRAWING, 'a:bodyPr'));
    body.appendChild(xml.createElementNS(DRAWING, 'a:lstStyle'));
    shape.appendChild(body);
  }
  if (
    shape
      .getElementsByTagNameNS(DRAWING, 'spLocks')[0]
      ?.getAttribute('noTextEdit')
      ?.match(/^(1|true)$/) ||
    Array.from(body.children).some(
      (p) =>
        p.localName === 'p' &&
        Array.from(p.children).some(
          (e) =>
            e.namespaceURI !== DRAWING ||
            !['pPr', 'r', 'br', 'endParaRPr'].includes(e.localName ?? ''),
        ),
    )
  )
    throw new Error('The notes contain protected content.');
  const paragraphs = Array.from(body.children).filter((p) => p.localName === 'p');
  for (const p of paragraphs) body.removeChild(p);
  for (const [index, line] of text.split('\n').entries()) {
    const p = xml.createElementNS(DRAWING, 'a:p');
    const style = paragraphs[index]?.getElementsByTagNameNS(DRAWING, 'pPr')[0];
    if (style) p.appendChild(style.cloneNode(true));
    const run = xml.createElementNS(DRAWING, 'a:r');
    const t = xml.createElementNS(DRAWING, 'a:t');
    t.textContent = line;
    run.appendChild(t);
    p.appendChild(run);
    body.appendChild(p);
  }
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
  const main = targetOf('', related(read('_rels/.rels'), 'officeDocument'));
  const doc = read(main);
  const list = doc.getElementsByTagNameNS(PRESENTATION, 'sldIdLst')[0];
  if (!list) throw new Error('The presentation has no slide list.');
  const slides = Array.from(list.children).filter(
    (el) => el.namespaceURI === PRESENTATION && el.localName === 'sldId',
  );
  if (edit.order === 'move') {
    const moving = slides[edit.slide - 1],
      target = slides[edit.to - 1];
    if (!moving || !target) throw new Error('Slide number out of range.');
    if (moving !== target)
      list.insertBefore(moving, edit.slide < edit.to ? target.nextSibling : target);
    documents.set(main, doc);
    return;
  }
  const mainRels = read(relPart(main));
  const types = read('[Content_Types].xml');
  const root = main.slice(0, main.lastIndexOf('/') + 1);
  const nextPart = (prefix: string) => {
    let n = 1;
    while (
      [prefix + n + '.xml', relPart(prefix + n + '.xml')].some(
        (name) => parts[name] || documents.has(name),
      )
    )
      n++;
    return prefix + n + '.xml';
  };
  const addPart = (part: string, kind: string, xml: Document, rels: Document) => {
    const override = types.createElementNS(contentTypes, 'Override');
    override.setAttribute('PartName', absolute(part));
    override.setAttribute(
      'ContentType',
      'application/vnd.openxmlformats-officedocument.presentationml.' + kind + '+xml',
    );
    types.documentElement!.appendChild(override);
    documents.set('[Content_Types].xml', types);
    documents.set(part, xml);
    documents.set(relPart(part), rels);
  };
  const removePart = (part: string) => {
    for (const el of Array.from(types.getElementsByTagNameNS(contentTypes, 'Override'))) {
      if (decodeURIComponent(el.getAttribute('PartName') ?? '') === '/' + part)
        el.parentNode!.removeChild(el);
    }
    documents.set('[Content_Types].xml', types);
    for (const key of [part, relPart(part)]) {
      delete parts[key];
      documents.delete(key);
    }
  };
  if (edit.order === 'notes') {
    const rels = read(relPart(edit.part));
    const existing = related(rels, 'notesSlide');
    if (existing) {
      const name = targetOf(edit.part, existing);
      const notes = read(name);
      setNotes(notes, edit.text);
      documents.set(name, notes);
      return;
    }
    const masterRel = related(mainRels, 'notesMaster');
    const master = masterRel
      ? targetOf(main, masterRel)
      : nextPart(root + 'notesMasters/notesMaster');
    if (!masterRel) {
      const theme = related(mainRels, 'theme');
      const masterRels = newRels();
      const source = targetOf(main, related(mainRels, 'slideMaster'));
      addRel(
        masterRels,
        'theme',
        theme ? targetOf(main, theme) : targetOf(source, related(read(relPart(source)), 'theme')),
      );
      addPart(master, 'notesMaster', emptySlide('notesMaster'), masterRels);
      const masterList = doc.createElementNS(PRESENTATION, 'p:notesMasterIdLst');
      const entry = doc.createElementNS(PRESENTATION, 'p:notesMasterId');
      entry.setAttributeNS(officeRel, 'r:id', addRel(mainRels, 'notesMaster', master));
      masterList.appendChild(entry);
      doc.documentElement!.insertBefore(
        masterList,
        doc.getElementsByTagNameNS(PRESENTATION, 'handoutMasterIdLst')[0] ?? list,
      );
      documents.set(main, doc);
      documents.set(relPart(main), mainRels);
    }
    const part = nextPart(root + 'notesSlides/notesSlide');
    const notes = emptySlide('notes');
    setNotes(notes, edit.text);
    const noteRels = newRels();
    addRel(noteRels, 'notesMaster', master);
    addRel(noteRels, 'slide', edit.part);
    addRel(rels, 'notesSlide', part);
    documents.set(relPart(edit.part), rels);
    addPart(part, 'notesSlide', notes, noteRels);
    return;
  }

  const source = edit.order === 'append' ? edit.layoutFrom : edit.part;
  const sourceRels = read(relPart(source));
  if (edit.order === 'delete' || edit.order === 'duplicate') {
    const slide = slides[edit.slide - 1];
    const rid = slide?.getAttributeNS(officeRel, 'id');
    const rel = relationships(mainRels).find((r) => r.getAttribute('Id') === rid);
    if (!slide || !rel || targetOf(main, rel) !== source)
      throw new Error('The slide changed. Read it again.');
    if (edit.order === 'delete') {
      if (slides.length <= 1) throw new Error('Keep at least one slide.');
      const note = related(sourceRels, 'notesSlide');
      const notes = note && targetOf(source, note);
      for (const path of Object.keys(parts)) {
        if (
          !path.endsWith('.rels') ||
          [relPart(source), relPart(main), notes && relPart(notes)].includes(path)
        )
          continue;
        for (const dest of internalTargets(path, read(path))) {
          if (dest === source || dest === notes)
            throw new Error('Another part links to this slide.');
        }
      }
      if (
        Array.from(doc.getElementsByTagNameNS('*', '*')).some(
          (el) =>
            el !== slide &&
            (el.getAttributeNS(officeRel, 'id') === rid ||
              (el.localName === 'sldId' && el.getAttribute('id') === slide.getAttribute('id'))),
        )
      )
        throw new Error('The slide is referenced by a section or custom show.');
      list.removeChild(slide);
      rel.parentNode!.removeChild(rel);
      removePart(source);
      if (notes) removePart(notes);
      documents.set(main, doc);
      documents.set(relPart(main), mainRels);
      return;
    }
  }
  const folder = source.slice(0, source.lastIndexOf('/') + 1);
  const part = nextPart(folder + 'slide');
  const layout = targetOf(source, related(sourceRels, 'slideLayout'));
  if (!parts[layout]) throw new Error('The slide layout is missing.');
  if (edit.order === 'duplicate') {
    const note = related(sourceRels, 'notesSlide');
    if (note) {
      const previous = targetOf(source, note);
      const name = nextPart(previous.slice(0, previous.lastIndexOf('/') + 1) + 'notesSlide');
      const rels = read(relPart(previous));
      const back = related(rels, 'slide');
      if (!back) throw new Error('Cannot copy unlinked notes.');
      back.setAttribute('Target', absolute(part));
      note.setAttribute('Target', absolute(name));
      addPart(name, 'notesSlide', read(previous), rels);
    }
    for (const rel of relationships(sourceRels)) {
      if (/\/(comments|comment|threadedComment)$/.test(rel.getAttribute('Type') ?? ''))
        throw new Error('The slide contains comments that cannot be duplicated safely.');
    }
    addPart(part, 'slide', read(source), sourceRels);
  } else {
    const rels = newRels();
    addRel(rels, 'slideLayout', layout);
    addPart(part, 'slide', emptySlide('sld'), rels);
  }
  const entry = doc.createElementNS(PRESENTATION, 'p:sldId');
  const numericId =
    slides.reduce((n, s) => Math.max(n, Number(s.getAttribute('id')) || 0), 255) + 1;
  if (numericId >= 2147483648) throw new Error('Slide id limit reached.');
  entry.setAttribute('id', String(numericId));
  entry.setAttributeNS(officeRel, 'r:id', addRel(mainRels, 'slide', part));
  list.insertBefore(entry, edit.order === 'duplicate' ? (slides[edit.slide] ?? null) : null);
  documents.set(main, doc);
  documents.set(relPart(main), mainRels);
}
