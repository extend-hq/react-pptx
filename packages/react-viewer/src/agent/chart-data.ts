import { XMLSerializer, type Element } from '@xmldom/xmldom';
import { strToU8, strFromU8, unzipSync, zipSync } from 'fflate/browser';
import { DeckXml, add, attrs, child, desc, drop, kids, need, chartNS } from './deck-xml';
import {
  absolute,
  addRel,
  contentTypes,
  officeRel,
  parseXml,
  relPart,
  relationships,
  targetOf,
} from './slide-order';
import { textValue } from './ops';
import type { PptxNativeOp } from './native-ops';

type ChartOp = Extract<PptxNativeOp, { op: 'addChart' | 'setChartData' }>;
const chartMime = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';
const bookMime = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const sheetNS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const column = (n: number) => String.fromCharCode(65 + n);
function workbook(op: ChartOp) {
  const rows: (string | number)[][] = [
    ['Category', ...op.series.map((s) => s.name)],
    ...op.categories.map((v, i) => [v, ...op.series.map((s) => s.values[i]!)]),
  ];
  const rel = (type: string, target: string) =>
    strToU8(
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="' +
        officeRel +
        '/' +
        type +
        '" Target="' +
        target +
        '"/></Relationships>',
    );
  const data = rows
    .map(
      (row, i) =>
        '<row r="' +
        (i + 1) +
        '">' +
        row
          .map((value, j) => {
            const ref = column(j) + (i + 1);
            if (typeof value === 'number') return '<c r="' + ref + '"><v>' + value + '</v></c>';
            const text = textValue(value)
              .replaceAll('&', '&amp;')
              .replaceAll('<', '&lt;')
              .replaceAll('>', '&gt;');
            return (
              '<c r="' +
              ref +
              '" t="inlineStr"><is><t xml:space="preserve">' +
              text +
              '</t></is></c>'
            );
          })
          .join('') +
        '</row>',
    )
    .join('');
  return zipSync({
    '[Content_Types].xml': strToU8(
      '<Types xmlns="' +
        contentTypes +
        '"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="' +
        bookMime +
        '.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="' +
        bookMime +
        '.worksheet+xml"/></Types>',
    ),
    '_rels/.rels': rel('officeDocument', 'xl/workbook.xml'),
    'xl/workbook.xml': strToU8(
      '<workbook xmlns="' +
        sheetNS +
        '" xmlns:r="' +
        officeRel +
        '"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>',
    ),
    'xl/_rels/workbook.xml.rels': rel('worksheet', 'worksheets/sheet1.xml'),
    'xl/worksheets/sheet1.xml': strToU8(
      '<worksheet xmlns="' + sheetNS + '"><sheetData>' + data + '</sheetData></worksheet>',
    ),
  });
}
function replaceData(source: Uint8Array, data: Uint8Array, plot: Element) {
  let size = 0;
  const files = unzipSync(source, {
    filter: ({ originalSize }) => {
      size += originalSize;
      if (size > 64 * 1024 * 1024)
        throw new Error('Embedded workbook exceeds the editing size limit.');
      return true;
    },
  });
  const read = (name: string) => {
    const part = files[name];
    if (!part) throw new Error('Unsupported embedded workbook structure.');
    return parseXml(strFromU8(part));
  };
  const doc = read('xl/workbook.xml');
  const root = doc.documentElement!,
    sheets = need(root, 'sheets');
  if (root.namespaceURI !== sheetNS || child(root, 'workbookProtection'))
    throw new Error('Unsupported or protected workbook.');
  const tabs = kids(sheets, 'sheet');
  const sheet = files['xl/worksheets/sheet1.xml'] && read('xl/worksheets/sheet1.xml');
  if (
    tabs.length === 1 &&
    tabs[0]!.getAttribute('name') === 'Sheet1' &&
    sheet &&
    !child(root, 'definedNames') &&
    !sheet.getElementsByTagNameNS(sheetNS, 'f').length &&
    !sheet.getElementsByTagNameNS(sheetNS, 'sheetProtection').length &&
    Object.keys(files).every(
      (k) =>
        k.endsWith('/') ||
        !k.startsWith('xl/') ||
        ['xl/workbook.xml', 'xl/_rels/workbook.xml.rels', 'xl/worksheets/sheet1.xml'].includes(k),
    )
  )
    return data;
  const rels = read('xl/_rels/workbook.xml.rels'),
    types = read('[Content_Types].xml');
  const names = new Set(tabs.map((t) => t.getAttribute('name')?.toLowerCase()));
  let n = 1;
  while (names.has('chartdata' + n) || files['xl/worksheets/chartData' + n + '.xml']) n++;
  const title = 'ChartData' + n;
  const path = 'xl/worksheets/chartData' + n + '.xml';
  const sheetId = 1 + tabs.reduce((id, t) => Math.max(id, Number(t.getAttribute('sheetId'))), 0);
  const tab = doc.createElementNS(sheetNS, 'sheet');
  sheets.appendChild(attrs(tab, { sheetId, name: title, 'r:id': addRel(rels, 'worksheet', path) }));
  const view = root.getElementsByTagNameNS(sheetNS, 'workbookView')[0];
  if (view) attrs(view, { activeTab: tabs.length });
  types.documentElement!.appendChild(
    attrs(types.createElementNS(contentTypes, 'Override'), {
      PartName: absolute(path),
      ContentType: bookMime + '.worksheet+xml',
    }),
  );
  files[path] = unzipSync(data)['xl/worksheets/sheet1.xml']!;
  const serialize = (xml: typeof doc) => strToU8(new XMLSerializer().serializeToString(xml));
  files['xl/workbook.xml'] = serialize(doc);
  files['xl/_rels/workbook.xml.rels'] = serialize(rels);
  files['[Content_Types].xml'] = serialize(types);
  for (const ser of kids(plot, 'ser'))
    for (const name of ['tx', 'cat', 'val']) {
      const formula = desc(need(ser, name), 'f', chartNS);
      formula.textContent = formula.textContent!.replace(/^Sheet1!/, title + '!');
    }
  return zipSync(files);
}
function writeCache(
  parent: Element,
  formula: string,
  values: string[] | number[],
  numeric = false,
) {
  const type = numeric ? 'num' : 'str';
  const ref = add(parent, 'c:' + type + 'Ref');
  add(ref, 'c:f').textContent = 'Sheet1!' + formula;
  const cache = add(ref, 'c:' + type + 'Cache');
  if (numeric) add(cache, 'c:formatCode').textContent = 'General';
  add(cache, 'c:ptCount', { val: values.length });
  values.forEach(
    (value, idx) => (add(add(cache, 'c:pt', { idx }), 'c:v').textContent = String(value)),
  );
}
function series(plot: Element, op: ChartOp) {
  const prev = kids(plot, 'ser');
  const next =
    prev.at(-1)?.nextSibling ??
    Array.from(plot.children).find((e) =>
      ['axId', 'dLbls', 'gapWidth', 'extLst'].includes(e.localName!),
    ) ??
    null;
  op.series.forEach(({ name, values }, i) => {
    const old = prev[i];
    const ser = old ?? add(plot, 'c:ser');
    if (!old && next) plot.insertBefore(ser, next);
    for (const tag of ['idx', 'order', 'tx', 'cat', 'val']) drop(child(ser, tag));
    const tail = [
      'spPr',
      'invertIfNegative',
      'pictureOptions',
      'marker',
      'explosion',
      'dPt',
      'dLbls',
      'trendline',
      'errBars',
      'shape',
      'smooth',
      'extLst',
    ];
    add(ser, 'c:idx', { val: i }, tail);
    add(ser, 'c:order', { val: i }, tail);
    const col = '$' + column(i + 1);
    writeCache(add(ser, 'c:tx', {}, tail), col + '$1', [name]);
    const end = ['shape', 'smooth', 'extLst'];
    writeCache(add(ser, 'c:cat', {}, end), '$A$2:$A$' + (values.length + 1), op.categories);
    writeCache(
      add(ser, 'c:val', {}, end),
      col + '$2:' + col + '$' + (values.length + 1),
      values,
      true,
    );
    for (const point of kids(ser, 'dPt'))
      if (Number(child(point, 'idx')?.getAttribute('val')) >= values.length) drop(point);
  });
  for (const removed of prev.slice(op.series.length)) drop(removed);
}

function newChart(op: Extract<ChartOp, { op: 'addChart' }>) {
  const space = parseXml('<c:chartSpace xmlns:c="' + chartNS + '"/>').documentElement!;
  const chart = add(space, 'c:chart'),
    area = add(chart, 'c:plotArea');
  add(area, 'c:layout');
  const type = op.chartType;
  const plot = add(area, 'c:' + (type === 'column' ? 'bar' : type) + 'Chart');
  const radial = type === 'pie' || type === 'doughnut';
  const bars = type === 'column' || type === 'bar';
  if (bars) add(plot, 'c:barDir', { val: type === 'column' ? 'col' : 'bar' });
  if (!radial) add(plot, 'c:grouping', { val: bars ? 'clustered' : 'standard' });
  add(plot, 'c:varyColors', { val: radial ? 1 : 0 });
  if (!radial) {
    for (const [i, key] of ['catAx', 'valAx'].entries()) {
      const id = i + 1;
      add(plot, 'c:axId', { val: id });
      const axis = add(area, 'c:' + key);
      add(axis, 'c:axId', { val: id });
      add(add(axis, 'c:scaling'), 'c:orientation', { val: 'minMax' });
      add(axis, 'c:delete', { val: 0 });
      add(axis, 'c:axPos', { val: (type === 'bar') === (i === 0) ? 'l' : 'b' });
      if (i === 1) {
        const grid = add(add(add(axis, 'c:majorGridlines'), 'c:spPr'), 'a:ln', { w: 6350 });
        add(add(grid, 'a:solidFill'), 'a:srgbClr', { val: 'DDE2E8' });
      }
      add(axis, 'c:majorTickMark', { val: 'none' });
      add(axis, 'c:minorTickMark', { val: 'none' });
      add(axis, 'c:tickLblPos', { val: 'nextTo' });
      add(axis, 'c:crossAx', { val: 3 - id });
      add(axis, 'c:crosses', { val: 'autoZero' });
    }
  }
  const legend = add(chart, 'c:legend');
  add(legend, 'c:legendPos', { val: 'b' });
  add(legend, 'c:layout');
  add(legend, 'c:overlay', { val: 0 });
  add(chart, 'c:plotVisOnly', { val: 1 });
  return space;
}
function shared(d: DeckXml, type: string, part: string) {
  let count = 0;
  for (const path of new Set([...Object.keys(d.parts), ...d.docs.keys()])) {
    if (!path.endsWith('.rels')) continue;
    const from = path.replace(/(^|\/)_rels\/([^/]+)\.rels$/, '$1$2');
    const doc = d.inspect(path);
    for (const r of relationships(doc)) {
      if (
        r.getAttribute('Type') === officeRel + '/' + type &&
        r.getAttribute('TargetMode') !== 'External' &&
        targetOf(from, r) === part &&
        ++count > 1
      )
        return true;
    }
  }
  return false;
}
export function chart(d: DeckXml, op: ChartOp) {
  const count = op.categories.length;
  if (
    !count ||
    !op.series.length ||
    op.series.length > 25 ||
    op.series.length * count > 50000 ||
    op.series.some((s) => s.values.length !== count || !s.values.every(Number.isFinite))
  )
    throw new Error(
      'Supply 1–25 numeric series of equal length matching the categories, up to 50000 points.',
    );
  const data = workbook(op);
  let part: string, space: Element;
  if (op.op === 'addChart') {
    space = newChart(op);
    part = d.create('ppt/charts/chart', '.xml', chartMime, new Uint8Array());
    add(d.frame(op.bounds, chartNS, 'Chart'), 'c:chart', { 'r:id': d.link('chart', part) });
  } else {
    const node = d.entries.get(op.block)?.node;
    if (node?.type !== 'chart') throw new Error('Choose a chart.');
    const ref = desc(d.object(op.block), 'chart', chartNS);
    const id = ref.getAttributeNS(officeRel, 'id')!;
    const original = targetOf(d.part, d.ref(d.part, id, 'chart'));
    const originalSpace = d.inspect(original).documentElement!;
    if (originalSpace.namespaceURI !== chartNS || child(originalSpace, 'pivotSource'))
      throw new Error('Unsupported chart data source.');
    const same = Array.from(d.root.getElementsByTagNameNS(chartNS, 'chart')).filter(
      (e) => e.getAttributeNS(officeRel, 'id') === id,
    );
    if (same.length > 1 || shared(d, 'chart', original)) {
      const folder = original.slice(0, original.lastIndexOf('/') + 1);
      part = d.create(folder + 'chart', '.xml', chartMime, new Uint8Array());
      const serialize = (el: Element) => new XMLSerializer().serializeToString(el);
      space = parseXml(serialize(originalSpace)).documentElement!;
      d.docs.set(
        relPart(part),
        parseXml(serialize(d.inspect(relPart(original), true).documentElement!)),
      );
      attrs(ref, { 'r:id': d.link('chart', part) });
      d.removeUnused(id);
    } else {
      part = original;
      space = originalSpace;
    }
    d.change.before = JSON.stringify(node.series);
  }
  d.docs.set(part, space.ownerDocument!);
  const ch = need(space, 'chart'),
    area = need(ch, 'plotArea');
  const plots = Array.from(area.children).filter((e) => e.localName?.endsWith('Chart'));
  const plot = plots[0];
  if (
    plots.length !== 1 ||
    !plot ||
    !['barChart', 'pieChart', 'doughnutChart', 'areaChart', 'lineChart'].includes(plot.localName!)
  )
    throw new Error('Unsupported chart type. Choose a single category plot.');
  if (plot.localName === 'pieChart' && op.series.length !== 1)
    throw new Error('Pie charts require one series.');
  series(plot, op);
  if (op.title !== undefined) {
    drop(child(ch, 'title'));
    drop(child(ch, 'autoTitleDeleted'));
    const deleted = add(ch, 'c:autoTitleDeleted', { val: op.title ? 0 : 1 });
    ch.insertBefore(deleted, ch.firstChild);
    if (op.title) {
      const title = add(ch, 'c:title');
      ch.insertBefore(title, deleted);
      const rich = add(add(title, 'c:tx'), 'c:rich');
      add(rich, 'a:bodyPr');
      add(rich, 'a:lstStyle');
      add(add(add(rich, 'a:p'), 'a:r'), 'a:t').textContent = textValue(op.title);
      add(title, 'c:layout');
      add(title, 'c:overlay', { val: 0 });
    }
  }
  const external = child(space, 'externalData');
  if (external) {
    const link = d.ref(part, external.getAttributeNS(officeRel, 'id')!, 'package');
    const path = targetOf(part, link);
    if (!path.toLowerCase().endsWith('.xlsx')) throw new Error('Unsupported embedded data source.');
    if (!d.parts[path]) throw new Error('Embedded workbook not found.');
    const updated = replaceData(d.parts[path]!, data, plot);
    if (shared(d, 'package', path))
      attrs(link, {
        Target: absolute(d.create('ppt/embeddings/data', '.xlsx', bookMime, updated)),
      });
    else d.parts[path] = updated;
  } else {
    const path = d.create('ppt/embeddings/data', '.xlsx', bookMime, data);
    const e = add(space, 'c:externalData', { 'r:id': d.link('package', path, part) }, [
      'printSettings',
      'userShapes',
      'extLst',
    ]);
    add(e, 'c:autoUpdate', { val: 0 });
  }
  d.report(
    'Chart and embedded workbook · ' +
      JSON.stringify({ title: op.title, categories: op.categories, series: op.series }),
  );
}
