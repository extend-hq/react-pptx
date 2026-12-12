import type { Element } from '@xmldom/xmldom';
import { DeckXml, add, attrs, child, drop } from './deck-xml';
import type { PptxNativeOp } from './native-ops';
import { PRESENTATION } from './slide-order';

function milliseconds(n: number, min = 0) {
  if (!Number.isSafeInteger(n) || n < min || n > 86400000)
    throw new Error('Timing is out of range.');
  return n;
}
function clear(d: DeckXml, key: string) {
  const node = child(d.root, key);
  if (d.root.getElementsByTagNameNS(PRESENTATION, key).length > Number(!!node))
    throw new Error('Unsupported alternate timing markup.');
  drop(node);
}
export function transition(d: DeckXml, op: Extract<PptxNativeOp, { op: 'setTransition' }>) {
  clear(d, 'transition');
  const current = d.patch.model.slides[op.slide - 1]!.transition;
  d.report(
    JSON.stringify({
      effect: op.effect,
      direction: op.direction,
      durationMs: op.durationMs,
      advanceAfterMs: op.advanceAfterMs,
      advanceOnClick: op.advanceOnClick,
    }),
    current?.effect?.kind ?? 'none',
  );
  if (op.effect === 'none' && op.advanceOnClick === undefined && op.advanceAfterMs === undefined)
    return;
  const t = add(d.root, 'p:transition', { advClick: op.advanceOnClick === false ? 0 : 1 }, [
    'timing',
    'extLst',
  ]);
  if (op.advanceAfterMs !== undefined) attrs(t, { advTm: milliseconds(op.advanceAfterMs) });
  if (op.durationMs !== undefined) {
    const dur = milliseconds(op.durationMs);
    attrs(t, { spd: dur < 750 ? 'fast' : dur > 1250 ? 'slow' : 'med' });
    const p14 = 'http://schemas.microsoft.com/office/powerpoint/2010/main';
    const mc = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
    t.setAttributeNS('http://www.w3.org/2000/xmlns/', 'xmlns:p14', p14);
    t.setAttributeNS(mc, 'mc:Ignorable', 'p14');
    t.setAttributeNS(p14, 'p14:dur', String(dur));
  }
  const directional = ['push', 'cover', 'uncover', 'wipe'].includes(op.effect);
  if (!directional && op.direction) throw new Error('Unsupported transition direction.');
  if (op.effect !== 'none')
    add(t, 'p:' + op.effect, directional ? { dir: (op.direction ?? 'left')[0]! } : {});
}
export function animations(d: DeckXml, op: Extract<PptxNativeOp, { op: 'setAnimations' }>) {
  if (op.animations.length > 100) throw new Error('Supply at most 100 animation effects.');
  const before = child(d.root, 'timing');
  if (
    before &&
    ['audio', 'video', 'cmd'].some(
      (name) => before.getElementsByTagNameNS(PRESENTATION, name).length,
    )
  )
    throw new Error('The timing sequence contains protected media actions.');
  d.report(
    op.animations.length ? JSON.stringify(op.animations) : 'Clear animations',
    before ? 'Existing animation sequence' : 'No animations',
  );
  clear(d, 'timing');
  if (!op.animations.length) return;
  let id = 1;
  const time = (
    parent: Element,
    props: Record<string, string | number>,
    delay?: number | string,
  ) => {
    const t = add(parent, 'p:cTn', { id: id++, ...props });
    if (delay !== undefined) add(add(t, 'p:stCondLst'), 'p:cond', { delay });
    return t;
  };
  const par = (parent: Element, props: Record<string, string | number>, delay?: number | string) =>
    add(time(add(parent, 'p:par'), props, delay), 'p:childTnLst');
  const root = par(add(add(d.root, 'p:timing'), 'p:tnLst'), {
    dur: 'indefinite',
    restart: 'never',
    nodeType: 'tmRoot',
  });
  const seq = add(root, 'p:seq', { concurrent: 1, nextAc: 'seek' });
  const main = add(time(seq, { dur: 'indefinite', nodeType: 'mainSeq' }), 'p:childTnLst');
  let click: Element | undefined,
    step: Element | undefined,
    elapsed = 0,
    end = 0;
  for (const entry of op.animations) {
    const { block, effect, trigger = 'onClick' } = entry;
    const node = d.entries.get(block)!.node!;
    d.object(block);
    const enter = effect === 'appear' || effect.endsWith('In');
    const filter = effect.startsWith('fade')
      ? 'fade'
      : effect.startsWith('wipe')
        ? 'wipe(right)'
        : '';
    const duration = milliseconds(entry.durationMs ?? (filter ? 500 : 1), 1);
    const delay = milliseconds(entry.delayMs ?? 0);
    if (!click || trigger === 'onClick') {
      click = par(main, { fill: 'hold' }, trigger === 'onClick' ? 'indefinite' : 0);
      elapsed = end = 0;
      step = undefined;
    }
    if (!step || trigger === 'afterPrevious') {
      elapsed = end;
      step = par(click, { fill: 'hold' }, elapsed);
    }
    end = Math.max(end, elapsed + duration + delay);
    const actions = par(
      step,
      {
        presetID: filter === 'fade' ? 10 : filter ? 22 : 1,
        presetClass: enter ? 'entr' : 'exit',
        presetSubtype: filter.startsWith('wipe') ? 8 : 0,
        fill: 'hold',
        nodeType: {
          onClick: 'clickEffect',
          withPrevious: 'withEffect',
          afterPrevious: 'afterEffect',
        }[trigger],
      },
      delay,
    );
    const behavior = (parent: Element, dur: number, start: number) => {
      const bh = add(parent, 'p:cBhvr');
      time(bh, { dur, fill: 'hold' }, start);
      add(add(bh, 'p:tgtEl'), 'p:spTgt', { spid: node.sourceId! });
      return bh;
    };
    const set = add(actions, 'p:set');
    const bh = behavior(set, filter ? 1 : duration, enter || !filter ? 0 : duration);
    add(add(bh, 'p:attrNameLst'), 'p:attrName').textContent = 'style.visibility';
    add(add(set, 'p:to'), 'p:strVal', { val: enter ? 'visible' : 'hidden' });
    if (filter)
      behavior(
        add(actions, 'p:animEffect', { transition: enter ? 'in' : 'out', filter }),
        duration,
        0,
      );
  }
  for (const side of ['Prev', 'Next'])
    add(
      add(
        add(add(seq, 'p:' + side.toLowerCase() + 'CondLst'), 'p:cond', {
          evt: 'on' + side,
          delay: 0,
        }),
        'p:tgtEl',
      ),
      'p:sldTgt',
    );
}
