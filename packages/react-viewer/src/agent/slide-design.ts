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
import { absolute, PRESENTATION } from './slide-order';
import { textValue, validateStyle } from './ops';
import { formatText, formatProperties, setFill } from './format';
import type { PptxNativeOp } from './native-ops';

type DesignOp = Extract<
  PptxNativeOp,
  {
    op:
      | 'setTheme'
      | 'setMaster'
      | 'setLayout'
      | 'setSlideLayout'
      | 'setPlaceholder'
      | 'addPlaceholder';
  }
>;
export function design(d: DeckXml, op: DesignOp) {
  const layout = d.linked(d.part, 'slideLayout');
  if (op.op === 'setSlideLayout') {
    if (!d.patch.model.layouts.some((l) => l.id === op.layoutId) || !d.parts[op.layoutId])
      throw new Error('Choose an existing layoutId.');
    attrs(d.relation(d.part, 'slideLayout'), { Target: absolute(op.layoutId) });
    d.report(op.layoutId, layout);
    return;
  }
  const master = d.linked(layout, 'slideMaster');
  if (op.op === 'setTheme') {
    if (!op.majorFont && !op.minorFont && !Object.keys(op.colors ?? {}).length)
      throw new Error('Supply theme colors or fonts.');
    const theme = d.linked(master, 'theme');
    const elements = need(d.read(theme).documentElement!, 'themeElements');
    const before: string[] = [],
      after: string[] = [];
    for (const [slot, value] of Object.entries(op.colors ?? {})) {
      const entry = need(need(elements, 'clrScheme'), slot);
      before.push(slot + ' ' + entry.children[0]?.getAttribute('val'));
      while (entry.firstChild) entry.removeChild(entry.firstChild);
      add(entry, 'a:srgbClr', { val: rgb(value) });
      after.push(slot + ' ' + value);
    }
    for (const key of ['majorFont', 'minorFont'] as const) {
      if (op[key] === undefined) continue;
      const face = textValue(op[key]).trim();
      if (!face) throw new Error('Supply a font family.');
      const latin = need(need(need(elements, 'fontScheme'), key), 'latin');
      before.push(key + ' ' + latin.getAttribute('typeface'));
      attrs(latin, { typeface: face });
      after.push(key + ' ' + face);
    }
    d.report(after.join(', '), before.join(', '));
    return;
  }
  const scope = op.op === 'setMaster' ? 'master' : op.op === 'setLayout' ? 'layout' : op.scope;
  const root = d.read(scope === 'master' ? master : layout).documentElement!;
  const common = need(root, 'cSld');
  if (op.op === 'setMaster' || op.op === 'setLayout') {
    if (!op.name && !op.background) throw new Error('Supply name or background.');
    const old = common.getAttribute('name') ?? scope;
    if (op.name !== undefined) attrs(common, { name: textValue(op.name) });
    if (op.background) {
      drop(child(common, 'bg'));
      if (op.background !== 'inherit') {
        const props = add(add(common, 'p:bg', {}, ['spTree']), 'p:bgPr');
        setFill(props, rgb(op.background));
        add(props, 'a:effectLst');
      }
    }
    d.report([op.name, op.background].filter(Boolean).join(' · '), old);
    return;
  }
  const tree = need(common, 'spTree');
  const all = Array.from(tree.getElementsByTagNameNS(PRESENTATION, 'ph'));
  let shape, placeholder: number;
  if (op.op === 'addPlaceholder') {
    const id =
      Array.from(tree.getElementsByTagNameNS(PRESENTATION, 'cNvPr')).reduce(
        (n, e) => Math.max(n, Number(e.getAttribute('id'))),
        0,
      ) + 1;
    placeholder = id;
    const idx = all.reduce((n, e) => Math.max(n, Number(e.getAttribute('idx'))), 0) + 1;
    shape = add(tree, 'p:sp');
    nonvisual(shape, 'Sp', id, op.placeholderType + ' ' + id);
    add(need(need(shape, 'nvSpPr'), 'nvPr'), 'p:ph', { type: op.placeholderType, idx });
    const props = add(shape, 'p:spPr');
    transform(props, op.bounds);
    add(add(props, 'a:prstGeom', { prst: 'rect' }), 'a:avLst');
  } else {
    placeholder = op.placeholder;
    const matches = all.filter(
      (e) =>
        e.parentElement?.parentElement &&
        need(e.parentElement.parentElement, 'cNvPr').getAttribute('id') === String(placeholder),
    );
    shape = matches[0]?.parentElement?.parentElement?.parentElement;
    if (matches.length !== 1 || !shape || shape.localName !== 'sp')
      throw new Error('Placeholder not found or ambiguous.');
    if (!op.fill && !op.style && !op.bounds && op.text === undefined)
      throw new Error('Supply placeholder changes.');
    checkLocks(
      shape,
      ...(op.bounds ? ['noMove', 'noResize'] : []),
      ...(op.style || op.text !== undefined ? ['noTextEdit'] : []),
    );
    if (op.bounds) transform(need(shape, 'spPr'), op.bounds);
  }
  if (op.fill) setFill(need(shape, 'spPr'), rgb(op.fill, true));
  const body = ensure(shape, 'p:txBody');
  const before = Array.from(body.getElementsByTagNameNS('*', 't'))
    .map((e) => e.textContent)
    .join(' ');
  ensure(body, 'a:bodyPr', ['lstStyle', 'p']);
  ensure(body, 'a:lstStyle', ['p']);
  if (op.text !== undefined || op.op === 'addPlaceholder') {
    if (body.getElementsByTagNameNS('*', 'fld').length)
      throw new Error('This placeholder contains protected fields.');
    for (const p of Array.from(body.children)) if (p.localName === 'p') drop(p);
    for (const line of textValue(op.text ?? '').split('\n'))
      add(add(add(body, 'a:p'), 'a:r'), 'a:t').textContent = line;
  }
  if (op.style) {
    validateStyle(op.style);
    for (const p of Array.from(body.children)) if (p.localName === 'p') formatText(p, op.style);
    const level = ensure(need(body, 'lstStyle'), 'a:lvl1pPr', [
      'lvl2pPr',
      'lvl3pPr',
      'lvl4pPr',
      'lvl5pPr',
      'lvl6pPr',
      'lvl7pPr',
      'lvl8pPr',
      'lvl9pPr',
      'extLst',
    ]);
    formatProperties(ensure(level, 'a:defRPr'), op.style);
  }
  d.report(
    scope +
      ' placeholder ' +
      placeholder +
      ' · ' +
      JSON.stringify({ text: op.text, bounds: op.bounds, style: op.style, fill: op.fill }),
    before,
  );
}
