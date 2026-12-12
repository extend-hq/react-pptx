import type { Element } from '@xmldom/xmldom';
import {
  DeckXml,
  add,
  attrs,
  child,
  desc,
  drop,
  ensure,
  insert,
  kids,
  need,
  rgb,
  tableNS,
} from './deck-xml';
import { formatText, setFill } from './format';
import { textValue, validateStyle } from './ops';
import type { PptxNativeOp } from './native-ops';

function cell(row: Element, value: string) {
  const tc = add(row, 'a:tc');
  const body = add(tc, 'a:txBody');
  add(body, 'a:bodyPr');
  add(body, 'a:lstStyle');
  for (const line of textValue(value).split('\n'))
    add(add(add(body, 'a:p'), 'a:r'), 'a:t').textContent = line;
  add(tc, 'a:tcPr');
  return tc;
}
function size(total: number, count: number, i: number) {
  const n = Math.round((total * (i + 1)) / count) - Math.round((total * i) / count);
  if (n < 1) throw new Error('Table dimensions are too small.');
  return n;
}
function merged(tc: Element) {
  return (
    ['rowSpan', 'gridSpan'].some((k) => Number(tc.getAttribute(k)) > 1) ||
    ['vMerge', 'hMerge'].some((k) => ['1', 'true'].includes(tc.getAttribute(k) ?? ''))
  );
}
const summary = (e: Element) =>
  Array.from(e.getElementsByTagNameNS('*', 't'))
    .map((t) => t.textContent)
    .join(' ');
type TableOp = Extract<
  PptxNativeOp,
  {
    op:
      | 'addTable'
      | 'insertTableRow'
      | 'insertTableColumn'
      | 'deleteTableRow'
      | 'deleteTableColumn'
      | 'mergeTableCells'
      | 'splitTableCell'
      | 'setCellStyle';
  }
>;
export function table(d: DeckXml, op: TableOp) {
  if (op.op === 'addTable') {
    const width = op.rows[0]?.length;
    if (
      !width ||
      width > 256 ||
      op.rows.length * width > 10000 ||
      op.rows.some((row) => row.length !== width)
    )
      throw new Error('Supply rectangular rows with 1–256 columns and at most 10000 cells.');
    const t = add(d.frame(op.bounds, tableNS, 'Table'), 'a:tbl');
    add(t, 'a:tblPr');
    const grid = add(t, 'a:tblGrid');
    for (let i = 0; i < width; i++) add(grid, 'a:gridCol', { w: size(op.bounds.width, width, i) });
    op.rows.forEach((values, i) => {
      const row = add(t, 'a:tr', { h: size(op.bounds.height, op.rows.length, i) });
      for (const value of values) cell(row, value);
    });
    d.report(op.rows.map((row) => row.join(' | ')).join('\n'));
    return;
  }
  if (d.entries.get(op.block)?.node?.type !== 'table') throw new Error('Choose a table.');
  const frame = d.object(op.block, 'noTextEdit', ...(op.op === 'setCellStyle' ? [] : ['noResize']));
  const t = desc(frame, 'tbl'),
    grid = need(t, 'tblGrid'),
    cols = kids(grid, 'gridCol'),
    rows = kids(t, 'tr');
  const matrix = rows.map((row) => kids(row, 'tc'));
  if (!rows.length || !cols.length || matrix.some((row) => row.length !== cols.length))
    throw new Error('Unsupported table structure.');
  const r = 'row' in op ? op.row - 1 : -1,
    c = 'column' in op ? op.column - 1 : -1;
  if (op.op === 'setCellStyle' || op.op === 'mergeTableCells' || op.op === 'splitTableCell') {
    const first = matrix[r]?.[c];
    if (!first) throw new Error('Cell out of range.');
    if (['hMerge', 'vMerge'].some((k) => ['1', 'true'].includes(first.getAttribute(k) ?? '')))
      throw new Error('Choose the top-left cell of the merge.');
    const address = 'R' + (r + 1) + 'C' + (c + 1);
    if (op.op === 'setCellStyle') {
      const props = ensure(first, 'a:tcPr');
      if (!op.fill && !op.stroke && !op.style && !op.vertical)
        throw new Error('Supply a cell style.');
      if (op.fill) {
        const paint = rgb(op.fill, true);
        for (const el of Array.from(props.children)) if (el.localName?.endsWith('Fill')) drop(el);
        const fill = add(props, paint === 'none' ? 'a:noFill' : 'a:solidFill', {}, [
          'headers',
          'extLst',
        ]);
        if (paint !== 'none') add(fill, 'a:srgbClr', { val: paint });
      }
      if (op.stroke) {
        const order = [
          'lnL',
          'lnR',
          'lnT',
          'lnB',
          'lnTlToBr',
          'lnBlToTr',
          'cell3D',
          'solidFill',
          'noFill',
          'pattFill',
          'gradFill',
          'blipFill',
          'headers',
          'extLst',
        ];
        for (let i = 0; i < 4; i++) {
          const line = ensure(props, 'a:' + order[i], order.slice(i + 1));
          if (!line.hasAttribute('w')) attrs(line, { w: 12700 });
          setFill(line, rgb(op.stroke, true));
        }
      }
      if (op.vertical)
        attrs(props, { anchor: { top: 't', middle: 'ctr', bottom: 'b' }[op.vertical] });
      if (op.style) {
        validateStyle(op.style);
        for (const p of kids(need(first, 'txBody'), 'p')) formatText(p, op.style);
      }
      const { block, op: _, ...style } = op;
      d.report(address + ' ' + JSON.stringify(style), summary(first));
      return;
    }
    const split = op.op === 'splitTableCell';
    const h = split ? Number(first.getAttribute('rowSpan') ?? 1) : op.endRow - r;
    const w = split ? Number(first.getAttribute('gridSpan') ?? 1) : op.endColumn - c;
    if (
      !Number.isInteger(w) ||
      !Number.isInteger(h) ||
      w < 1 ||
      h < 1 ||
      w * h < 2 ||
      r + h > rows.length ||
      c + w > cols.length
    )
      throw new Error('Choose a valid merged range.');
    const before: string[] = [];
    for (let y = 0; y < h; y++)
      for (let x = 0; x < w; x++) {
        const tc = matrix[r + y]![c + x]!;
        before.push(summary(tc));
        if (split) {
          for (const key of ['gridSpan', 'rowSpan', 'vMerge', 'hMerge']) tc.removeAttribute(key);
        } else {
          if (merged(tc)) throw new Error('Split existing merges first.');
          if (x) attrs(tc, { hMerge: 1 });
          else if (w > 1) attrs(tc, { gridSpan: w });
          if (y) attrs(tc, { vMerge: 1 });
          else if (h > 1) attrs(tc, { rowSpan: h });
          if (x || y) {
            const body = need(tc, 'txBody');
            const origin = need(first, 'txBody');
            for (const p of kids(body, 'p')) {
              if (summary(p) || child(p, 'fld')) insert(origin, p);
              else drop(p);
            }
            add(body, 'a:p');
          }
        }
      }
    d.report(
      (split ? 'Split ' : 'Merge ') + address + ' to R' + (r + h) + 'C' + (c + w),
      before.join(' | '),
    );
    return;
  }
  const byRow = 'row' in op;
  const at = byRow ? r : c;
  const items = byRow ? rows : cols;
  const adding = op.op === 'insertTableRow' || op.op === 'insertTableColumn';
  if (at < 0 || at >= items.length + Number(adding)) throw new Error('Table index out of range.');
  if (matrix.some((row) => row.some(merged)))
    throw new Error('Split merged cells before resizing a table.');
  const values = adding ? op.values : undefined;
  if (values && values.length !== (byRow ? cols.length : rows.length))
    throw new Error('Value count does not match the table.');
  if (!adding && items.length === 1) throw new Error('Keep at least one row and column.');
  if (
    adding &&
    ((rows.length + Number(byRow)) * (cols.length + Number(!byRow)) > 10000 ||
      (!byRow && cols.length >= 256))
  )
    throw new Error('Table size limit reached.');
  const measure = byRow ? 'h' : 'w';
  const dim = Number((items[at] ?? items.at(-1)!).getAttribute(measure));
  const ext = need(need(frame, 'xfrm'), 'ext');
  const axis = byRow ? 'cy' : 'cx';
  const next = Number(ext.getAttribute(axis)) + (adding ? dim : -dim);
  if (!Number.isSafeInteger(next) || dim <= 0 || next <= 0)
    throw new Error('Invalid table dimensions.');
  attrs(ext, { [axis]: next });
  const label = (byRow ? 'Row ' : 'Column ') + (at + 1);
  if (adding) {
    if (byRow) {
      const row = add(t, 'a:tr', { h: dim });
      if (rows[at]) t.insertBefore(row, rows[at]!);
      cols.forEach((_, i) => cell(row, values?.[i] ?? ''));
    } else {
      const col = add(grid, 'a:gridCol', { w: dim });
      if (cols[at]) grid.insertBefore(col, cols[at]!);
      rows.forEach((row, i) => {
        const tc = cell(row, values?.[i] ?? '');
        if (matrix[i]![at]) row.insertBefore(tc, matrix[i]![at]!);
      });
    }
    d.report(label + ' ' + (values ?? []).join(' | '), rows.length + ' × ' + cols.length);
  } else {
    d.report(
      'Remove ' + label,
      (byRow ? matrix[at]! : matrix.map((row) => row[at]!)).map(summary).join(' | '),
    );
    drop(items[at]);
    if (!byRow) for (const row of matrix) drop(row[at]);
  }
}
