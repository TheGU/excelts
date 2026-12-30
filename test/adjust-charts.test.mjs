import assert from 'node:assert/strict';
import { test } from 'node:test';
import { Workbook } from '@thegu/excelts';
import {
  anchor,
  chart as chartXml,
  chartFrame,
  corners,
  drawingFile,
  resave,
  saved,
  shape,
} from './kept-fixture.mjs';

function setup(adjustReferences = true) {
  const book = new Workbook();
  book.adjustReferences = adjustReferences;
  const data = book.addWorksheet('Data');
  const other = book.addWorksheet("Bob's list");
  for (const sheet of [data, other])
    for (let row = 1; row <= 9; row++)
      sheet.getRow(row).values = ['m' + row, row, row * 2, row * 3];
  return { book, data, other };
}
const at = (range) =>
  [range.tl, range.br].flatMap((corner) => (corner ? [corner.nativeCol, corner.nativeRow] : []));
const formulas = (text) => [...text.matchAll(/<c:f>([^<]*)</g)].map((match) => match[1]);

test('every reference of a new chart follows the cells', async () => {
  const { book, data, other } = setup();
  const options = {
    type: 'column',
    title: { ref: 'A1' },
    series: [
      {
        name: { ref: '$B$1' },
        categories: 'A2:A5',
        values: 'b2:b5',
        color: { argb: 'FFC00000' },
      },
      { name: 'Fixed A9', categories: "'Bob''s list'!A2:A5", values: "'bob''s LIST'!$C2:C$5" },
      { values: 'Data!C2:Data!C5' },
    ],
    axes: {
      category: { title: { ref: "'Bob''s list'!A1" }, reverse: true },
      value: { title: { ref: 'Data!B1' }, min: 0, numFmt: '0.0' },
    },
    altText: 'About A2:A5',
  };
  const chart = data.addChart(options, 'F2:K12');
  const { series, axes } = chart.options;
  data.insertRow(4, ['new', 1, 2, 3]);
  assert.equal(data.getCharts()[0], chart);
  assert.deepEqual(chart.options, {
    ...options,
    series: [
      { ...options.series[0], categories: 'A2:A6', values: 'B2:B6' },
      options.series[1],
      { values: 'Data!C2:C6' },
    ],
  });
  // What did not change stays the same frozen object.
  assert.equal(chart.options.series[1], series[1]);
  assert.equal(chart.options.axes, axes);
  data.insertRow(1, []);
  data.spliceColumns(1, 0, []);
  other.spliceRows(2, 1);
  other.spliceColumns(1, 0, []);
  const moved = {
    ...options,
    title: { ref: 'B2' },
    series: [
      { ...options.series[0], name: { ref: '$C$2' }, categories: 'B3:B7', values: 'C3:C7' },
      {
        ...options.series[1],
        categories: "'Bob''s list'!B2:B4",
        values: "'bob''s LIST'!$D2:D$4",
      },
      { values: 'Data!D3:D7' },
    ],
    axes: {
      category: { title: { ref: "'Bob''s list'!B1" }, reverse: true },
      value: { ...options.axes.value, title: { ref: 'Data!C2' } },
    },
  };
  assert.deepEqual(chart.options, moved);
  assert.throws(() => (chart.options = {}), TypeError);
  assert.throws(() => (chart.options.series[0].values = 'A1'), TypeError);
  assert.throws(() => (chart.options.axes.value.title.ref = 'A1'), TypeError);
  assert.throws(() => chart.options.series.push({ values: 'A1' }), TypeError);

  const { text } = await saved(book);
  assert.deepEqual(formulas(text['xl/charts/chart1.xml']), [
    'Data!$B$2',
    'Data!$C$2',
    'Data!$B$3:$B$7',
    'Data!$C$3:$C$7',
    "'Bob''s list'!$B$2:$B$4",
    "'Bob''s list'!$D$2:$D$4",
    'Data!$D$3:$D$7',
    "'Bob''s list'!$B$1",
    'Data!$C$2',
  ]);
  const copy = new Workbook();
  copy.model = book.model;
  assert.deepEqual(copy.getWorksheet('Data').getCharts()[0].options, moved);
});

test('a chart leaves out what has lost all its cells', async () => {
  const { book, data, other } = setup();
  const chart = other.addChart(
    {
      type: 'line',
      title: { ref: 'Data!A1' },
      series: [
        { name: { ref: 'Data!B1' }, categories: 'Data!A2:A5', values: 'Data!B2:B5' },
        { name: { ref: 'Data!C1' }, categories: 'Data!A2:A5', values: 'Data!C2:C5' },
      ],
      axes: { value: { title: { ref: 'Data!A1' }, min: 0 } },
    },
    'F2:K12',
  );
  data.spliceColumns(3, 1);
  assert.deepEqual(chart.options.series, [
    { name: { ref: 'Data!B1' }, categories: 'Data!A2:A5', values: 'Data!B2:B5' },
  ]);
  data.spliceColumns(1, 1);
  const left = {
    type: 'line',
    series: [{ name: { ref: 'Data!A1' }, values: 'Data!A2:A5' }],
    axes: { value: { min: 0 } },
  };
  assert.deepEqual(chart.options, left);
  // The new content of a replaced row stands in the same place.
  data.spliceRows(1, 2, ['Costs'], [5]);
  assert.deepEqual(chart.options, left);
  data.spliceRows(1, 1);
  assert.deepEqual(chart.options.series, [{ values: 'Data!A1:A4' }]);
  const { bytes } = await saved(book);
  const [again] = (await new Workbook().xlsx.load(bytes)).getWorksheet("Bob's list").getCharts();
  assert.deepEqual(again.options.series, [{ values: 'Data!$A$1:$A$4' }]);
});

test('a chart without any series is removed', async () => {
  const { book, data, other } = setup();
  const own = data.addChart({ type: 'pie', series: [{ values: 'B2:B5' }] }, 'F2:K12');
  const far = other.addChart(
    { type: 'pie', series: [{ values: 'Data!B2:B5' }] },
    { tl: 'F2', ext: { width: 300, height: 200 } },
  );
  const kept = other.addChart({ type: 'pie', series: [{ values: 'B2:B5' }] }, 'F20:K32');
  data.spliceRows(2, 4);
  assert.deepEqual(data.getCharts(), []);
  assert.deepEqual(other.getCharts(), [kept]);
  assert.equal(data.removeChart(own), false);
  assert.equal(other.removeChart(far), false);
  // The caller can still see what the chart was.
  assert.equal(own.options.series[0].values, 'B2:B5');
  assert.equal(Object.keys((await saved(book)).text).filter((n) => /charts\/c/.test(n)).length, 1);
});

test('new charts and shapes move like pictures', () => {
  const { book, data, other } = setup();
  const options = { type: 'pie', series: [{ values: "'Bob''s list'!A1:A3" }] };
  const id = book.addImage({ extension: 'png', base64: 'AAAA' });
  const corner = { tl: { col: 1, row: 4 }, br: { col: 4, row: 9 } };
  const size = { tl: { col: 1, row: 4 }, ext: { width: 200, height: 100 } };
  const pairs = ['twoCell', 'oneCell', 'absolute'].flatMap((editAs) =>
    [corner, size].map((position) => {
      data.addImage(id, { ...position, editAs });
      return [
        data.addChart(options, { ...position, editAs }),
        data.getImages().at(-1),
        data.addShape({ text: 'See A5' }, { ...position, editAs }),
      ];
    }),
  );
  const ranges = pairs.map(([chart]) => chart.range);
  const shapes = pairs.map(([, , shape]) => [shape, shape.range, shape.options]);
  const agree = (what) => {
    for (const [i, [chart, picture, shape]] of pairs.entries()) {
      for (const { range } of [chart, shape]) {
        assert.deepEqual(range.tl.model, picture.range.tl.model, `${what} ${i}`);
        assert.deepEqual(range.br?.model, picture.range.br?.model, `${what} ${i}`);
        assert.deepEqual(range.ext, picture.range.ext, `${what} ${i}`);
      }
      assert.equal(chart.range, ranges[i]);
      assert.deepEqual([shape, shape.range, shape.options], shapes[i]);
      assert.equal(shape.options, shapes[i][2]);
    }
  };
  data.insertRow(7, []);
  agree('inside');
  assert.deepEqual(at(pairs[0][0].range), [1, 4, 4, 10]);
  assert.deepEqual(at(pairs[2][0].range), [1, 4, 4, 9]);
  assert.equal(pairs[1][0].range.ext.height, 120);
  assert.equal(pairs[3][0].range.ext.height, 100);
  data.insertRow(1, []);
  agree('above');
  assert.deepEqual(at(pairs[0][0].range), [1, 5, 4, 11]);
  assert.deepEqual(at(pairs[4][0].range), [1, 4, 4, 9]);
  data.spliceColumns(1, 3);
  agree('deleted');
  other.insertRow(1, []);
  agree('another sheet');
  assert.deepEqual(pairs[0][0].options.series, [{ values: "'Bob''s list'!A2:A4" }]);
  assert.equal(data.getCharts().length, 6);
  assert.deepEqual(
    data.getShapes(),
    shapes.map(([shape]) => shape),
  );
});

test('an edit that throws leaves charts and pivot tables alone', () => {
  const { data, other } = setup();
  const chart = other.addChart({ type: 'pie', series: [{ values: 'Data!B2:B5' }] }, 'F2:K12');
  data.getRow(20).values = ['Region', 'Amount'];
  const pivot = other.addPivotTable({
    ref: 'N3',
    source: 'Data!A20:B22',
    rows: ['Region'],
    values: [{ field: 'Amount' }],
  });
  const before = structuredClone([chart.options, pivot]);
  data.getCell('Z1').value = { formula: `Data!$A$99+${'1+'.repeat(4090)}1` };
  assert.throws(() => data.insertRow(1, []), RangeError);
  assert.throws(() => data.spliceRows(2, 4, ...Array(5).fill([])), RangeError);
  assert.deepEqual([chart.options, { ...pivot }], before);
  assert.deepEqual(other.getCharts(), [chart]);
});

test('without the setting charts stay', () => {
  const { data } = setup(false);
  const chart = data.addChart({ type: 'pie', series: [{ values: 'B2:B5' }] }, 'F2:K12');
  const { options } = chart;
  data.insertRow(1, []);
  data.spliceRows(2, 9);
  assert.equal(chart.options, options);
  assert.deepEqual(at(chart.range), [5, 1, 11, 12]);
  assert.deepEqual(data.getCharts(), [chart]);
});

const series = (formula) =>
  chartXml('Sales', '')
    .replace('Data!$A$1:$A$3', formula)
    .replace('<c:val>', '<c:tx><c:strRef><c:f>Data!$B$9</c:f></c:strRef></c:tx><c:val>');
const links = [
  ['c', 'chart', 'chart1'],
  ['d', 'chart', 'chart2'],
];
const parts = { chart1: series('Data!$A$1:$A$3'), chart2: series('Other!$A$1:$A$3') };
const file = (extra = {}) =>
  drawingFile({
    anchors:
      anchor(chartFrame(1, 'c'), 4, 5) +
      `<xdr:oneCellAnchor>${corners(1, 20).replace(/<xdr:to>.*/, '')}<xdr:ext cx="952500" cy="476250"/>${chartFrame(2, 'd')}<xdr:clientData/></xdr:oneCellAnchor>`,
    links,
    parts,
    ...extra,
  });

test('a loaded chart says the same as its moved markup', async () => {
  const { book } = await resave(await file());
  book.adjustReferences = true;
  const [data, other] = book.worksheets;
  const [first, second] = data.getCharts();
  const again = async () =>
    (await new Workbook().xlsx.load((await saved(book)).bytes)).worksheets[0].getCharts();
  const plain = (charts) =>
    charts.map(({ options, range }) => ({
      options,
      corners: [range.tl.model, range.br?.model],
      ext: range.ext,
    }));
  data.insertRow(2, []);
  assert.deepEqual(data.getCharts(), [first, second]);
  assert.equal(data.getCharts()[0], first);
  assert.deepEqual(first.options.series, [
    { name: { ref: 'Data!$B$10' }, values: 'Data!$A$1:$A$4' },
  ]);
  assert.deepEqual(at(first.range), [4, 6, 8, 12]);
  assert.deepEqual(at(second.range), [1, 21]);
  assert.deepEqual(plain(await again()), plain(data.getCharts()));
  // A corner that the caller moves still counts.
  first.range.tl.nativeCol = 2;
  data.spliceColumns(1, 0, [], []);
  assert.deepEqual(at(first.range), [4, 6, 10, 12]);
  other.spliceRows(1, 3);
  data.spliceColumns(3, 1);
  assert.deepEqual(first.options.series, [{ name: { ref: 'Data!$C$10' }, values: 'Data!#REF!' }]);
  assert.deepEqual(second.options.series, [{ name: { ref: 'Data!$C$10' }, values: 'Other!#REF!' }]);
  assert.deepEqual(plain(await again()), plain(data.getCharts()));
  assert.throws(() => (first.options = {}), TypeError);
  assert.equal(data.removeChart(first), true);
  assert.deepEqual(data.getCharts(), [second]);
  const copy = new Workbook();
  copy.model = book.model;
  assert.deepEqual(plain(copy.worksheets[0].getCharts()), plain([second]));
});

test('a loaded shape keeps its object and says where its markup is', async () => {
  const linked = shape(2, 'one').replace('textlink=""', 'textlink="$A$2"');
  const { book } = await resave(
    await drawingFile({ anchors: anchor(chartFrame(1, 'c')) + anchor(linked, 2, 5), links, parts }),
  );
  book.adjustReferences = true;
  const [sheet] = book.worksheets;
  const [one] = sheet.getShapes();
  const { options } = one;
  sheet.insertRow(1, []);
  sheet.spliceColumns(3, 0, []);
  assert.equal(sheet.getShapes()[0], one);
  assert.equal(one.options, options);
  assert.deepEqual(at(one.range), [3, 6, 7, 12]);
  one.range.br.nativeRow = 20;
  sheet.insertRow(9, []);
  assert.deepEqual(at(one.range), [3, 6, 7, 21]);
  const { bytes, text } = await saved(book);
  assert.match(text['xl/drawings/drawing1.xml'], /textlink="\$A\$3"/);
  const [again] = (await new Workbook().xlsx.load(bytes)).worksheets[0].getShapes();
  assert.deepEqual(at(again.range), [3, 6, 7, 21]);
  assert.equal(sheet.removeShape(one), true);
  assert.deepEqual(sheet.getShapes(), []);
  assert.equal(sheet.getCharts().length, 1);
});

test('a loaded chart with an embedded workbook says what it said', async () => {
  const book = await new Workbook().xlsx.load(
    await file({
      parts: {
        chart1: series('Data!$A$1:$A$3').replace(
          '</c:chartSpace>',
          '<c:externalData r:id="book"/></c:chartSpace>',
        ),
        chart2: series('Data!$A$1:$A$3'),
        'embeddings/book.xlsx': Uint8Array.of(80, 75, 3, 4),
      },
      below: { chart1: [['book', 'package', 'embeddings/book.xlsx']] },
    }),
  );
  book.adjustReferences = true;
  const [data] = book.worksheets;
  data.insertRow(1, []);
  assert.deepEqual(
    data.getCharts().map(({ options }) => options.series[0].values),
    ['Data!$A$1:$A$3', 'Data!$A$2:$A$4'],
  );
});
