import assert from 'node:assert/strict';
import { test } from 'node:test';
import { Workbook } from '@thegu/excelts';
import {
  anchor,
  chart,
  chartFrame,
  chartNs,
  compatibility,
  corners,
  drawingFile,
  frame,
  group,
  main,
  picture,
  resave,
  saved,
  shape,
} from './kept-fixture.mjs';

/** A file with one chart whose chart element holds this markup. */
const file = (content, options = {}) =>
  drawingFile({
    anchors: anchor(chartFrame(2, 'c')),
    links: [['c', 'chart', 'chart1']],
    parts: {
      chart1: `<c:chartSpace xmlns:c="${chartNs}" xmlns:a="${main}"><c:chart>${content}</c:chart></c:chartSpace>`,
    },
    ...options,
  });
const charts = async (bytes) =>
  (await new Workbook().xlsx.load(await bytes)).getWorksheet('Data').getCharts();
const rich = (text) => `<c:title><c:tx><c:rich><a:bodyPr/>${text}</c:rich></c:tx></c:title>`;
const run = (text) => `<a:r><a:t>${text}</a:t></a:r>`;
const ref = (kind, formula) =>
  `<c:${kind}Ref><c:f>${formula}</c:f><c:${kind}Cache><c:ptCount val="1"/><c:pt idx="0"><c:v>9</c:v></c:pt></c:${kind}Cache></c:${kind}Ref>`;
const ser = (inside) => `<c:ser><c:idx val="0"/><c:order val="0"/>${inside}</c:ser>`;
const plot = (inside) => `<c:plotArea><c:layout/>${inside}</c:plotArea>`;

test('a loaded chart says what it shows', async () => {
  const axis = (name, id, title) =>
    `<c:${name}><c:axId val="${id}"/>${title}<c:crossAx val="1"/></c:${name}>`;
  const [found, ...more] = await charts(
    file(
      rich(`<a:p>${run('Sales')}${run(' &amp; costs')}</a:p><a:p>${run('2024')}</a:p>`) +
        plot(
          `<c:barChart><c:barDir val="bar"/><c:grouping val="percentStacked"/>${ser(
            `<c:tx>${ref('str', "'My data'!$B$1")}</c:tx><c:cat>${ref('str', "'My data'!$A$2:$A$4")}</c:cat><c:val>${ref('num', "'My data'!$B$2:$B$4")}</c:val>`,
          )}${ser(
            `<c:tx><c:v>Fixed</c:v></c:tx><c:val><c:numLit><c:ptCount val="1"/></c:numLit></c:val>`,
          )}<c:axId val="7"/><c:axId val="8"/></c:barChart>${axis('valAx', 8, rich(`<a:p>${run('Amount')}</a:p>`))}${axis('catAx', 7, `<c:title><c:tx>${ref('str', 'Data!$A$1')}</c:tx></c:title>`)}`,
        ) +
        '<c:legend><c:legendPos val="t"/></c:legend>',
    ),
  );
  assert.equal(more.length, 0);
  assert.equal(found.type, 'bar');
  assert.equal(found.loaded, true);
  assert.deepEqual(found.options, {
    type: 'bar',
    title: 'Sales & costs\n2024',
    series: [
      {
        name: { ref: "'My data'!$B$1" },
        categories: "'My data'!$A$2:$A$4",
        values: "'My data'!$B$2:$B$4",
      },
      { name: 'Fixed' },
    ],
    axes: { category: { title: { ref: 'Data!$A$1' } }, value: { title: 'Amount' } },
    stacked: 'percent',
    legend: 'top',
  });
  assert.throws(() => (found.options.series[0].values = 'A1'), TypeError);
  assert.equal(found.range.editAs, 'twoCell');
  assert.equal(found.range.tl.col, 1);
  assert.equal(found.range.br.model.nativeRow, 7);
});

test('the type of a loaded chart', async () => {
  const one = (name, inside = '') => plot(`<c:${name}>${inside}</c:${name}>`);
  for (const [content, type] of [
    [one('barChart', '<c:barDir val="col"/>'), 'column'],
    [one('barChart'), 'column'],
    [one('barChart', '<c:barDir val="bar"/>'), 'bar'],
    [one('lineChart'), 'line'],
    [one('areaChart'), 'area'],
    [one('pieChart'), 'pie'],
    [one('doughnutChart'), 'doughnut'],
    [one('scatterChart'), 'scatter'],
    [one('radarChart'), 'other'],
    [one('bar3DChart', '<c:barDir val="bar"/>'), 'other'],
    [one('toString'), 'other'],
    [plot('<c:barChart/><c:lineChart/>'), 'other'],
    [plot('<c:lineChart/><c:lineChart/>'), 'other'],
    [plot(''), 'other'],
    ['', 'other'],
  ]) {
    const [found] = await charts(file(content));
    assert.equal(found.type, type, content);
    assert.deepEqual(found.options, { type, series: [], legend: false });
  }
  const combined = await charts(
    file(
      plot(
        `<c:barChart>${ser(`<c:val>${ref('num', 'A1:A3')}</c:val>`)}</c:barChart><c:lineChart>${ser(`<c:val>${ref('num', 'B1:B3')}</c:val>`)}</c:lineChart>`,
      ),
    ),
  );
  assert.deepEqual(combined[0].options.series, [{ values: 'A1:A3' }, { values: 'B1:B3' }]);
});

test('only what can be read is listed', async () => {
  const long = 'x'.repeat(40000);
  const [found] = await charts(
    file(
      '<c:title/>' +
        plot(
          `<c:scatterChart><c:grouping val="standard"/>${ser(
            `<c:tx><c:v>_xD800_</c:v></c:tx><c:xVal>${ref('num', long)}</c:xVal><c:yVal>${ref('num', '(Data!$A$1,Data!$A$3)')}</c:yVal>`,
          )}<c:axId val="1"/><c:axId val="2"/></c:scatterChart><c:valAx><c:axId val="1"/>${rich(`<a:p>${run('x')}</a:p>`)}</c:valAx><c:valAx><c:axId val="2"/>${rich(`<a:p>${run('y')}</a:p>`)}</c:valAx>`,
        ) +
        '<c:legend><c:legendPos val="tr"/></c:legend>',
    ),
  );
  assert.deepEqual(found.options, {
    type: 'scatter',
    series: [{ values: '(Data!$A$1,Data!$A$3)' }],
    axes: { category: { title: 'x' }, value: { title: 'y' } },
  });
  const [many] = await charts(file(plot(`<c:barChart>${ser('').repeat(300)}</c:barChart>`)));
  assert.equal(many.options.series.length, 255);
});

/** A picture, a chart, a group with a chart, and a newer chart. */
const waterfall = 'http://schemas.microsoft.com/office/drawing/2014/chartex';
const several = () =>
  drawingFile({
    anchors:
      anchor(picture(1, 'p')) +
      anchor(chartFrame(2, 'c'), 6) +
      anchor(group(3, chartFrame(4, 'd') + shape(5, 'label')), 12) +
      anchor(picture(6, 'p'), 18) +
      `<xdr:oneCellAnchor>${corners(1, 20).replace(/<xdr:to>.*/, '')}<xdr:ext cx="952500" cy="476250"/>${chartFrame(7, 'e')}<xdr:clientData/></xdr:oneCellAnchor>` +
      anchor(
        `<mc:AlternateContent xmlns:mc="${compatibility}"><mc:Choice xmlns:cx1="http://schemas.microsoft.com/office/drawing/2015/9/8/chartex" Requires="cx1">${frame(8, `<cx:chart xmlns:cx="${waterfall}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="x"/>`, waterfall)}</mc:Choice><mc:Fallback>${shape(8, 'newer')}</mc:Fallback></mc:AlternateContent>`,
        24,
      ),
    links: [
      ['p', 'image', '../media/image1.png'],
      ['c', 'chart', 'chart1'],
      ['d', 'chart', 'chart2'],
      ['e', 'chart', 'chart3'],
      ['x', 'chartEx', 'chartEx1'],
    ],
    parts: {
      chart1: chart('One'),
      chart2: chart('Two'),
      chart3: chart('Three'),
      chartEx1: `<cx:chartSpace xmlns:cx="${waterfall}"><cx:chart/></cx:chartSpace>`,
    },
  });

// A search of all axes for each reference took minutes for a file of a few kilobytes.
test('many axes take no longer than their number', async () => {
  const count = 60_000;
  const started = performance.now();
  const [found] = await charts(
    file(
      plot(
        `<c:barChart>${'<c:axId val="z"/>'.repeat(count)}</c:barChart>${'<c:valAx/>'.repeat(count)}`,
      ),
    ),
  );
  assert.equal(found.type, 'column');
  assert.ok(performance.now() - started < 5000);
});

test('charts inside groups are not listed, and new charts come last', async () => {
  const { book, text } = await resave(await several());
  const sheet = book.getWorksheet('Data');
  const found = sheet.getCharts();
  assert.deepEqual(
    found.map(({ type, options }) => [type, options.title]),
    [
      ['column', 'One'],
      ['column', 'Three'],
      ['other', undefined],
    ],
  );
  assert.deepEqual(found[1].range.ext, { width: 100, height: 50 });
  assert.equal(found[1].range.editAs, 'oneCell');
  assert.deepEqual(sheet.getCharts(), found);
  assert.ok(sheet.getCharts().every((item, i) => item === found[i]));
  // Looking at charts leaves the kept markup alone.
  assert.deepEqual(
    (await saved(book)).text['xl/drawings/drawing1.xml'],
    text['xl/drawings/drawing1.xml'],
  );

  const added = sheet.addChart({ type: 'pie', series: [{ values: 'A1:A3' }] }, 'A30:C40');
  assert.deepEqual(sheet.getCharts(), [...found, added]);
  const next = await saved(book);
  const names = Array.from(
    next.text['xl/drawings/drawing1.xml'].matchAll(/<xdr:cNvPr id="(\d+)" name="(\w+ \d+)"/g),
    ([, id, name]) => id + ' ' + name,
  );
  assert.deepEqual(names, [
    '1 Picture 1',
    '2 Object 2',
    '3 Group 3',
    '4 Object 4',
    '5 Shape 5',
    '6 Picture 2',
    '7 Object 7',
    '8 Object 8',
    '8 Shape 8',
    '9 Chart 9',
  ]);
  const again = await new Workbook().xlsx.load(next.bytes);
  assert.deepEqual(
    again
      .getWorksheet('Data')
      .getCharts()
      .map(({ type, loaded }) => [type, loaded]),
    [
      ['column', true],
      ['column', true],
      ['other', true],
      ['pie', true],
    ],
  );
});

test('removeChart takes a loaded chart out of the file', async () => {
  const { book } = await resave(await several());
  const sheet = book.getWorksheet('Data');
  const [first, second, newer] = sheet.getCharts();
  assert.equal(sheet.removeChart(first), true);
  assert.equal(sheet.removeChart(first), false);
  assert.equal(sheet.removeChart(newer), true);
  assert.deepEqual(sheet.getCharts(), [second]);
  const { text } = await saved(book);
  const parts = Object.keys(text).filter((name) => /charts\/|chartEx/.test(name));
  assert.deepEqual(parts, ['xl/charts/chart1.xml', 'xl/charts/chart2.xml']);
  assert.match(text['xl/charts/chart1.xml'], />Two</);
  assert.equal(sheet.getImages().length, 2);

  // The last object of a drawing leaves no empty part behind.
  const only = await new Workbook().xlsx.load(await file(''));
  only.getWorksheet('Data').removeChart(only.getWorksheet('Data').getCharts()[0]);
  assert.ok(!('preserved' in only.getWorksheet('Data').model));
  assert.ok(!Object.keys((await saved(only)).text).some((name) => name.includes('drawing')));
});

test('a loaded chart can move', async () => {
  const { book, text } = await resave(await several());
  const sheet = book.getWorksheet('Data');
  const [first, sized] = sheet.getCharts();
  first.range.tl.col = 7;
  first.range.br.model = { nativeCol: 14, nativeColOff: 100, nativeRow: 9, nativeRowOff: 0 };
  assert.throws(() => (sized.range.ext.width = 5), TypeError);
  const { text: moved } = await saved(book);
  const drawing = 'xl/drawings/drawing1.xml';
  assert.equal(
    moved[drawing],
    text[drawing]
      .replace('<xdr:from><xdr:col>6<', '<xdr:from><xdr:col>7<')
      .replace(
        '<xdr:to><xdr:col>10</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>7<',
        '<xdr:to><xdr:col>14</xdr:col><xdr:colOff>100</xdr:colOff><xdr:row>9<',
      ),
  );
  assert.equal(sheet.getCharts()[0], first);
  assert.equal(sheet.removeChart(first), true);
  assert.equal(sheet.getCharts().length, 2);
  sized.range.tl.row = 3;
  const copy = new Workbook();
  copy.model = book.model;
  assert.equal(copy.getWorksheet('Data').getCharts()[0].range.tl.row, 3);
});

test('the content of a chart can move to a new one', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const options = {
    type: 'line',
    title: 'One\nTwo & _x0041_',
    series: [
      { name: { ref: 'Data!$B$1' }, categories: 'Data!$A$2:$A$4', values: 'Data!$B$2:$B$4' },
    ],
    axes: { category: { title: 'Month' }, value: { title: { ref: 'Data!$B$1' } } },
    stacked: true,
    legend: 'right',
  };
  sheet.addChart(options, 'D2:K20');
  const loaded = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const target = loaded.getWorksheet('Data');
  const [old] = target.getCharts();
  assert.deepEqual(old.options, options);
  target.removeChart(old);
  const next = target.addChart({ ...old.options, type: 'area' }, old.range);
  assert.equal(next.type, 'area');
  assert.deepEqual(next.range.tl.model, old.range.tl.model);
});

test('models carry what was read of a loaded chart', async () => {
  const { book } = await resave(await several());
  const sheet = book.getWorksheet('Data');
  const { model } = book;
  assert.ok(!('charts' in model.worksheets[0]));
  for (const source of [model, structuredClone(model)]) {
    const copy = new Workbook();
    copy.model = source;
    assert.deepEqual(
      copy
        .getWorksheet('Data')
        .getCharts()
        .map(({ type, loaded, options }) => [type, loaded, options]),
      sheet.getCharts().map(({ type, loaded, options }) => [type, loaded, options]),
    );
  }
  const broken = (change) => {
    const next = structuredClone(sheet.model);
    change(next.preserved.drawings[0]);
    assert.throws(() => (sheet.model = next), TypeError);
    assert.equal(sheet.getCharts().length, 3);
  };
  broken((drawing) => (drawing.chart = 5));
  broken((drawing) => (drawing.chart.options = undefined));
  broken((drawing) => (drawing.chart.options.type = 'radar'));
  broken((drawing) => (drawing.chart.options.series = {}));
  broken((drawing) => (drawing.chart.options.series[0].values = 5));
  broken((drawing) => (drawing.chart.editAs = 'none'));
  broken((drawing) => {
    drawing.xml = drawing.xml.map((item) =>
      item.slot === 'corner' ? { ...item, nativeCol: 99999 } : item,
    );
  });
  broken((drawing) => (drawing.xml = drawing.xml.filter((item) => item.slot !== 'corner')));
});

test('a chart at an impossible place is kept but not listed', async () => {
  const far = anchor(chartFrame(2, 'c')).replace('<xdr:col>1<', '<xdr:col>20000<');
  const { book, text } = await resave(await file('', { anchors: far }));
  assert.deepEqual(book.getWorksheet('Data').getCharts(), []);
  assert.ok('xl/charts/chart1.xml' in text);
});
