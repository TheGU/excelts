import assert from 'node:assert/strict';
import { test } from 'node:test';
import { Workbook } from '@thegu/excelts';

const types = ['column', 'bar', 'line', 'area', 'pie', 'doughnut', 'scatter'];
const series = [{ values: 'B2:B4' }];
const newSheet = (name = 'Data') => new Workbook().addWorksheet(name);
const corner = (col, row) => ({ nativeCol: col, nativeColOff: 0, nativeRow: row, nativeRowOff: 0 });

test('addChart returns a small object with a frozen copy of the options', () => {
  const sheet = newSheet();
  const input = {
    type: 'column',
    title: 'Sales by month',
    series: [
      {
        name: { ref: 'B1' },
        categories: "'My data'!$A$2:$A$13",
        values: 'B2:B13',
        color: { argb: 'ff8800' },
      },
    ],
    axes: { category: { title: 'Month' }, value: { title: { ref: 'B1' }, min: 0, numFmt: '0.0' } },
    dataLabels: { value: true },
    stacked: 'percent',
    legend: false,
    altText: 'Sales of each month',
  };
  const chart = sheet.addChart(input, 'D2:K20');
  assert.equal(chart.type, 'column');
  assert.equal(chart.loaded, false);
  const expected = structuredClone(input);
  expected.series[0].color.argb = 'FFFF8800';
  assert.deepEqual(chart.options, expected);
  input.series[0].values = 'C2:C13';
  input.axes.value.min = 5;
  assert.deepEqual(chart.options, expected);
  assert.throws(() => (chart.options.series[0].values = 'C1'), TypeError);
  assert.throws(() => (chart.options.axes.value.min = 1), TypeError);
  assert.throws(() => chart.options.series.push({}), TypeError);
  assert.throws(() => (chart.options = {}), TypeError);
  assert.deepEqual(chart.range.tl.model, corner(3, 1));
  assert.deepEqual(chart.range.br.model, corner(11, 20));
  assert.equal(chart.range.editAs, 'oneCell');
});

test('getCharts lists charts in the order they were added and removeChart takes one away', () => {
  const sheet = newSheet();
  assert.deepEqual(sheet.getCharts(), []);
  const charts = types.map((type) => sheet.addChart({ type, series }, 'D2:K20'));
  assert.deepEqual(sheet.getCharts(), charts);
  assert.deepEqual(
    sheet.getCharts().map(({ type }) => type),
    types,
  );
  assert.equal(sheet.removeChart(charts[2]), true);
  assert.equal(sheet.removeChart(charts[2]), false);
  assert.deepEqual(sheet.getCharts(), charts.toSpliced(2, 1));
  assert.equal(newSheet().removeChart(charts[0]), false);
  for (const value of [undefined, null, {}, 0, { ...charts[0] }])
    assert.throws(() => sheet.removeChart(value), TypeError);
  assert.equal(sheet.getCharts().length, 6);
  assert.deepEqual(sheet.getImages(), []);
});

test('a chart takes the same positions as a picture', () => {
  const sheet = newSheet();
  const range = (position) => sheet.addChart({ type: 'pie', series }, position).range;
  assert.deepEqual(range('B2').br.model, corner(2, 2));
  const sized = range({ tl: { col: 1.5, row: 2 }, ext: { width: 400, height: 300 } });
  assert.equal(sized.tl.col, 1.5);
  assert.deepEqual(sized.ext, { width: 400, height: 300 });
  assert.equal(sized.br, undefined);
  const both = range({ tl: { col: 0, row: 0 }, br: { col: 4, row: 9 }, editAs: 'twoCell' });
  assert.equal(both.editAs, 'twoCell');
  assert.deepEqual(both.br.model, corner(4, 9));
  assert.deepEqual(range({ tl: 'B3', br: 'D9' }).tl.model, corner(1, 2));
  // The position of another chart or picture will do. Its corners are copied.
  const copy = range(both);
  both.br.col = 6;
  assert.equal(copy.br.col, 4);
  assert.throws(() => (both.editAs = 'absolute'), TypeError);

  const picture = sheet.workbook.addImage({ extension: 'png', base64: 'AAAA' });
  sheet.addImage(picture, 'A1:B2');
  assert.deepEqual(range(sheet.getImages()[0].range).br.model, corner(2, 2));

  const count = sheet.getCharts().length;
  const tl = { col: 0, row: 0 };
  const ext = { width: 10, height: 10 };
  for (const [position, message] of [
    ['', /./],
    [undefined, /position/],
    [null, /position/],
    [5, /position/],
    [{ tl }, /Missing chart dimensions/],
    [{ tl, ext: { width: -1, height: 1 } }, /Invalid chart dimensions/],
    [{ tl: { col: 5, row: 5 }, br: { col: 1, row: 9 } }, /Invalid chart rectangle/],
    [{ tl: { col: 16384, row: 0 }, ext }, /Chart starts outside sheet/],
    [{ tl, ext, editAs: 'none' }, /Invalid chart positioning mode/],
    [{ tl, ext, rotation: 45 }, /rotation/],
    [{ tl, ext, hyperlinks: { hyperlink: 'https://example.org' } }, /hyperlinks/],
    [{ tl, ext, altText: 'text' }, /altText/],
  ])
    assert.throws(() => sheet.addChart({ type: 'pie', series }, position), message);
  assert.equal(sheet.getCharts().length, count);
});

test('unset options stay unset', () => {
  const sheet = newSheet();
  const options = {
    type: 'line',
    title: null,
    series: [{ values: 'B2', name: undefined, categories: null, color: null }],
    stacked: null,
    markers: undefined,
    lines: null,
    legend: null,
    dataLabels: null,
    axes: null,
    altText: null,
  };
  const only = { type: 'line', series: [{ values: 'B2' }] };
  assert.deepEqual(sheet.addChart(options, 'A1').options, only);
  const axes = { category: { title: null, gridlines: undefined }, value: null };
  assert.deepEqual(sheet.addChart({ ...only, axes }, 'A1').options.axes, { category: {} });
});

test('settings that a chart cannot have are refused by name', () => {
  const sheet = newSheet();
  const refused = (change, name, error = TypeError) =>
    assert.throws(
      () => sheet.addChart({ type: 'column', series, ...change }, 'A1:B2'),
      (thrown) => {
        assert.ok(thrown instanceof error, thrown);
        assert.ok(thrown.message.includes(name), thrown.message);
        return true;
      },
    );
  for (const options of [undefined, null, 'column', []])
    assert.throws(() => sheet.addChart(options, 'A1:B2'), TypeError);

  refused({ type: undefined }, 'type');
  refused({ type: 'radar' }, 'type', RangeError);
  refused({ type: 'toString' }, 'type', RangeError);
  refused({ type: 5 }, 'type');
  refused({ colour: 'red' }, 'colour');
  refused({ toString: () => '' }, 'toString');
  refused({ title: 5 }, 'title');
  refused({ title: {} }, 'title');
  refused({ title: { ref: 'A1', bold: true } }, 'title.bold');
  refused({ title: { ref: 'A1:B1' } }, 'title.ref', RangeError);
  refused({ title: '\ud800' }, 'title');
  refused({ stacked: 'yes' }, 'stacked');
  refused({ stacked: 1 }, 'stacked');
  refused({ legend: 'middle' }, 'legend', RangeError);
  refused({ legend: true }, 'legend');
  refused({ altText: 1 }, 'altText');
  refused({ dataLabels: true }, 'dataLabels');
  refused({ dataLabels: { value: 'yes' } }, 'dataLabels.value');
  refused({ dataLabels: { position: 'top' } }, 'dataLabels.position');
  refused({ axes: [] }, 'axes');
  refused({ axes: { x: {} } }, 'axes.x');
  refused({ axes: { value: { min: '0' } } }, 'axes.value.min');
  refused({ axes: { value: { min: NaN } } }, 'axes.value.min', RangeError);
  refused({ axes: { value: { max: Infinity } } }, 'axes.value.max', RangeError);
  refused({ axes: { value: { min: 5, max: 5 } } }, 'axes.value.max', RangeError);
  refused({ axes: { value: { majorUnit: 0 } } }, 'axes.value.majorUnit', RangeError);
  refused({ axes: { value: { numFmt: 4 } } }, 'axes.value.numFmt');
  refused({ axes: { value: { numFmt: '' } } }, 'axes.value.numFmt', RangeError);
  refused({ axes: { value: { reverse: 'no' } } }, 'axes.value.reverse');
  refused({ axes: { value: { gridlines: 1 } } }, 'axes.value.gridlines');
  refused({ axes: { value: { type: 'log' } } }, 'axes.value.type');

  refused({ series: undefined }, 'series');
  refused({ series: 'B2:B4' }, 'series');
  refused({ series: [] }, 'series', RangeError);
  refused({ series: Array(256).fill(series[0]) }, 'series', RangeError);
  refused({ series: [undefined] }, 'series[0]');
  refused({ series: [{}] }, 'series[0].values');
  refused({ series: [...series, { values: 'B2:B4', colour: 'red' }] }, 'series[1].colour');
  refused({ series: [{ values: 'B2:B4', color: 'red' }] }, 'series[0].color');
  refused({ series: [{ values: 'B2:B4', color: {} }] }, 'series[0].color', RangeError);
  refused({ series: [{ values: 'B2:B4', color: { argb: 'red' } }] }, 'series[0].color', RangeError);
  refused({ series: [{ values: 'B2:B4', color: { indexed: 5 } }] }, 'series[0].color.indexed');
  refused({ series: [{ values: 'B2:B4', name: { ref: 5 } }] }, 'series[0].name.ref');
  for (const values of [
    'B2:C4',
    'B',
    'B:B',
    '2:2',
    'A0',
    'XFE1',
    '',
    'Data!',
    '!A1',
    "'Data!A1",
    'Data!A1:Other!A5',
    '[1]Data!A1',
    'A1:A2:A3',
    '(A1:A2,A4)',
    'Totals',
  ])
    refused({ series: [{ values }] }, 'series[0].values', RangeError);
  refused({ series: [{ values: ['B2'] }] }, 'series[0].values');
  refused({ series: [{ values: 'B2', categories: 'A1:B2' }] }, 'series[0].categories', RangeError);
  assert.deepEqual(sheet.getCharts(), []);
});

test('settings go only with the types that have them', () => {
  const sheet = newSheet();
  const add = (options) => sheet.addChart({ series, ...options }, 'A1:B2');
  const accepted = (types, options) => {
    for (const type of ['column', 'bar', 'line', 'area', 'pie', 'doughnut', 'scatter'])
      if (types.includes(type)) add({ type, ...options });
      else
        assert.throws(
          () => add({ type, ...options }),
          (error) =>
            error instanceof RangeError && error.message.includes(Object.keys(options)[0]) && true,
          type,
        );
  };
  const stackable = ['column', 'bar', 'line', 'area'];
  const round = ['pie', 'doughnut'];
  accepted(stackable, { stacked: true });
  accepted(stackable, { stacked: 'percent' });
  accepted(types, { stacked: false });
  accepted(['line', 'scatter'], { markers: true });
  accepted(['scatter'], { lines: true });
  accepted([...stackable, 'scatter'], { axes: { value: { min: 0 } } });
  accepted(['scatter'], { axes: { category: { min: 0 } } });
  accepted(['scatter'], { axes: { category: { max: 5 } } });
  accepted(['scatter'], { axes: { category: { majorUnit: 5 } } });
  accepted(round, { dataLabels: { percent: true } });
  accepted(
    types.filter((type) => type !== 'pie'),
    { series: [...series, ...series] },
  );
  assert.throws(() => add({ type: 'scatter', markers: false }), /markers/);
  add({ type: 'scatter', markers: false, lines: true });
  add({ type: 'column', series: Array(255).fill(series[0]) });
});

test('worksheet and workbook models carry new charts as plain data', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const image = book.addImage({ extension: 'png', base64: 'AAAA' });
  sheet.addImage(image, 'A1:B2');
  const options = { type: 'bar', title: { ref: 'B1' }, series: [{ values: 'Data!B2:B4' }] };
  sheet.addChart(options, 'D2:K20');
  sheet.addImage(image, 'A3:B4');
  sheet.addChart(
    { type: 'pie', series },
    { tl: { col: 1, row: 1 }, ext: { width: 200, height: 100 }, editAs: 'absolute' },
  );
  const { charts } = sheet.model;
  assert.deepEqual(charts, [
    { options, range: { tl: corner(3, 1), br: corner(11, 20), editAs: 'oneCell' }, index: 1 },
    {
      options: { type: 'pie', series },
      range: { tl: corner(1, 1), ext: { width: 200, height: 100 }, editAs: 'absolute' },
      index: 2,
    },
  ]);
  assert.equal(sheet.model.media.length, 2);
  assert.ok(!('charts' in newSheet().model));

  for (const model of [book.model, structuredClone(book.model)]) {
    const copy = new Workbook();
    copy.model = model;
    const [first] = copy.getWorksheet('Data').getCharts();
    assert.deepEqual(copy.getWorksheet('Data').model.charts, charts);
    first.range.tl.col = 0;
    assert.equal(sheet.getCharts()[0].range.tl.col, 3);
  }
  const other = newSheet('Copy');
  other.addChart({ type: 'line', series }, 'A1');
  const model = JSON.parse(JSON.stringify({ ...sheet.model, media: [] }));
  other.model = { ...model, name: 'Copy' };
  assert.deepEqual(
    other.getCharts().map(({ type }) => type),
    ['bar', 'pie'],
  );
  // An assigned model keeps the text of a reference.
  assert.equal(other.getCharts()[0].options.series[0].values, 'Data!B2:B4');
  for (const empty of [null, undefined, []]) {
    other.model = { ...other.model, charts: empty };
    assert.deepEqual(other.getCharts(), []);
  }
});

test('a model with an invalid chart changes nothing', () => {
  const sheet = newSheet();
  const chart = sheet.addChart({ type: 'pie', series }, 'D2:K20');
  const { model } = sheet;
  const [record] = model.charts;
  for (const charts of [
    {},
    'chart',
    [null],
    [{ ...record, options: { ...record.options, type: 'radar' } }],
    [{ ...record, options: undefined }],
    [{ ...record, range: undefined }],
    [{ ...record, range: { tl: { col: 0, row: 0 } } }],
    [{ ...record, index: -1 }],
    [{ ...record, index: 0.5 }],
    [{ ...record, index: '1' }],
  ]) {
    assert.throws(() => (sheet.model = { ...model, charts }), Error, JSON.stringify(charts));
    assert.deepEqual(sheet.getCharts(), [chart]);
  }
  const { index: _, ...withoutIndex } = record;
  sheet.model = { ...model, charts: [withoutIndex] };
  assert.equal(sheet.getCharts().length, 1);
});
