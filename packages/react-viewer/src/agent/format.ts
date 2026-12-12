import type { Element } from '@xmldom/xmldom';
import { DRAWING } from './slide-order';
import type { PptxTextStyle, PptxParagraphStyle } from './ops';

const make = (parent: Element, name: string) =>
  parent.ownerDocument!.createElementNS(DRAWING, 'a:' + name);
const child = (parent: Element, name: string) =>
  Array.from(parent.children).find((c) => c.namespaceURI === DRAWING && c.localName === name);
function place(parent: Element, node: Element, before: string[]) {
  parent.insertBefore(
    node,
    Array.from(parent.children).find((c) => before.includes(c.localName ?? '')) ?? null,
  );
}
export function setFill(parent: Element, color: string) {
  for (const el of Array.from(parent.children))
    if (
      el.namespaceURI === DRAWING &&
      ['solidFill', 'noFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill'].includes(
        el.localName ?? '',
      )
    )
      parent.removeChild(el);
  const fill = make(parent, color === 'none' ? 'noFill' : 'solidFill');
  if (color !== 'none') {
    const rgb = make(fill, 'srgbClr');
    rgb.setAttribute('val', color.replace(/^#/, '').toUpperCase());
    fill.appendChild(rgb);
  }
  parent.insertBefore(
    fill,
    Array.from(parent.children).find(
      (el) =>
        !(parent.localName === 'spPr' ? ['xfrm', 'prstGeom', 'custGeom'] : ['ln']).includes(
          el.localName ?? '',
        ),
    ) ?? null,
  );
}
export function formatProperties(props: Element, style: PptxTextStyle) {
  if (style.bold !== undefined) props.setAttribute('b', style.bold ? '1' : '0');
  if (style.italic !== undefined) props.setAttribute('i', style.italic ? '1' : '0');
  if (style.underline !== undefined) props.setAttribute('u', style.underline ? 'sng' : 'none');
  if (style.strike !== undefined)
    props.setAttribute('strike', style.strike ? 'sngStrike' : 'noStrike');
  if (style.fontSizePt !== undefined)
    props.setAttribute('sz', String(Math.round(style.fontSizePt * 100)));
  if (style.color) setFill(props, style.color);
  if (style.highlight !== undefined) {
    const existing = child(props, 'highlight');
    if (existing) props.removeChild(existing);
    if (style.highlight !== 'none') {
      const highlight = make(props, 'highlight');
      const rgb = make(props, 'srgbClr');
      rgb.setAttribute('val', style.highlight.replace(/^#/, '').toUpperCase());
      highlight.appendChild(rgb);
      place(props, highlight, [
        'uLnTx',
        'uLn',
        'uFillTx',
        'uFill',
        'latin',
        'ea',
        'cs',
        'sym',
        'hlinkClick',
        'hlinkMouseOver',
        'rtl',
        'extLst',
      ]);
    }
  }
  if (style.fontFamily) {
    const font = child(props, 'latin') ?? make(props, 'latin');
    font.setAttribute('typeface', style.fontFamily);
    if (!font.parentNode)
      place(props, font, ['ea', 'cs', 'sym', 'hlinkClick', 'hlinkMouseOver', 'rtl', 'extLst']);
  }
}

export function formatText(
  p: Element,
  style: PptxTextStyle,
  range?: { start: number; end: number },
  editRun?: (props: Element) => void,
) {
  let offset = 0;
  if (!range && !editRun) {
    if (style.highlight === 'none') {
      const paragraph = child(p, 'pPr');
      const defaults = paragraph && child(paragraph, 'defRPr');
      if (defaults) formatProperties(defaults, { highlight: 'none' });
    }
    const props = child(p, 'endParaRPr') ?? make(p, 'endParaRPr');
    if (!props.parentNode) p.appendChild(props);
    formatProperties(props, style);
  }
  for (const run of Array.from(p.children)) {
    if (run.localName === 'br') {
      offset++;
      continue;
    }
    if (run.localName !== 'r') continue;
    const text = child(run, 't')?.textContent ?? '';
    const start = range ? Math.max(0, range.start - offset) : 0;
    const end = range ? Math.min(text.length, range.end - offset) : text.length;
    offset += text.length;
    if (range && end <= start) continue;
    const piece = (value: string) => {
      const copy = run.cloneNode(true) as Element;
      child(copy, 't')!.textContent = value;
      return copy;
    };
    if (start) p.insertBefore(piece(text.slice(0, start)), run);
    if (end < text.length) p.insertBefore(piece(text.slice(end)), run.nextSibling);
    if (start || end < text.length) child(run, 't')!.textContent = text.slice(start, end);
    const props = child(run, 'rPr') ?? make(run, 'rPr');
    if (!props.parentNode) run.insertBefore(props, run.firstChild);
    if (editRun) editRun(props);
    else formatProperties(props, style);
  }
}
export function formatParagraph(p: Element, style: PptxParagraphStyle) {
  const props = child(p, 'pPr') ?? make(p, 'pPr');
  if (!props.parentNode) p.insertBefore(props, p.firstChild);
  if (style.align)
    props.setAttribute(
      'algn',
      { left: 'l', center: 'ctr', right: 'r', justify: 'just', distributed: 'dist' }[style.align],
    );
  if (style.level !== undefined) props.setAttribute('lvl', String(style.level));
  if (style.bullet !== undefined) {
    for (const el of Array.from(props.children))
      if (['buNone', 'buAutoNum', 'buChar', 'buBlip'].includes(el.localName ?? ''))
        props.removeChild(el);
    const bullet = make(props, style.bullet ? 'buChar' : 'buNone');
    if (style.bullet) bullet.setAttribute('char', '•');
    place(props, bullet, ['tabLst', 'defRPr', 'extLst']);
  }
}
