import assert from 'node:assert/strict';
import { test } from 'node:test';
import { Workbook } from '@thegu/excelts';
import {
  anchor,
  chart,
  chartFrame,
  corners,
  drawingFile,
  frame,
  group,
  office,
  picture,
  pivotCache,
  pivotFile,
  pivotRecords,
  pivotTable,
  resave,
  saved,
  shape,
} from './kept-fixture.mjs';

const drawing = 'xl/drawings/drawing1.xml';
const load = async (bytes) => {
  const book = await new Workbook().xlsx.load(await bytes);
  book.adjustReferences = true;
  return book;
};
const all = (xml, pattern) => [...xml.matchAll(pattern)].map((match) => match[1]);
/** The column and row of each corner. */
const places = (xml) =>
  [
    ...xml.matchAll(
      /<xdr:(from|to)><xdr:col>(\d+)<\/xdr:col><xdr:colOff>\d+<\/xdr:colOff><xdr:row>(\d+)</g,
    ),
  ].map(([, , col, row]) => `${col},${row}`);

const extended = 'http://schemas.microsoft.com/office/drawing/2012/chart';
const newer = 'http://schemas.microsoft.com/office/drawing/2014/chartex';
const series = (formula) => chart('Sales').replace('Data!$A$1:$A$3', formula);

test('the formulas of a kept chart follow the cells', async () => {
  const filtered = `<c:extLst><c:ext uri="{02D57815-91ED-43cb-92C2-25804820EDAC}" xmlns:c15="${extended}"><c15:filteredBarSeries><c15:ser><c15:formulaRef><c15:sqref>(Data!$A$1:$A$3,Data!$C$9)</c15:sqref></c15:formulaRef><c15:f>Data!$B$2</c15:f></c15:ser></c15:filteredBarSeries></c:ext></c:extLst>`;
  const waterfall = `<cx:chart xmlns:cx="${newer}" xmlns:r="${office}" r:id="x"/>`;
  const book = await load(
    drawingFile({
      anchors: anchor(chartFrame(1, 'c'), 4, 20) + anchor(frame(2, waterfall, newer), 4, 40),
      links: [
        ['c', 'chart', 'chart1'],
        ['x', 'chartEx', 'chartEx1'],
      ],
      parts: {
        chart1: chart('A &amp; B', filtered),
        chartEx1: `<cx:chartSpace xmlns:cx="${newer}"><cx:chartData><cx:data id="0"><cx:numDim type="val"><cx:f dir="row">Data!$A$2:$A$3</cx:f><cx:nf>Data!$A$1</cx:nf></cx:numDim></cx:data></cx:chartData></cx:chartSpace>`,
      },
    }),
  );
  const chartPart = async () => (await saved(book)).text['xl/charts/chart1.xml'];
  const before = await chartPart();
  const [sheet, other] = book.worksheets;
  sheet.insertRow(3, [9]);
  sheet.spliceColumns(1, 0, []);
  const { text } = await saved(book);
  assert.deepEqual(all(text['xl/charts/chart1.xml'], /<c:f>([^<]*)</g), ['Data!$B$1:$B$4']);
  assert.deepEqual(all(text['xl/charts/chart1.xml'], /<c15:sqref>([^<]*)</g), [
    '(Data!$B$1:$B$4,Data!$D$10)',
  ]);
  assert.deepEqual(all(text['xl/charts/chart1.xml'], /<c15:f>([^<]*)</g), ['Data!$C$2']);
  assert.deepEqual(all(text['xl/charts/chartEx1.xml'], /<cx:n?f(?: dir="row")?>([^<]*)</g), [
    'Data!$B$2:$B$4',
    'Data!$B$1',
  ]);
  // Only the references change. Excel reads the cells again and renews the values.
  assert.equal(
    text['xl/charts/chart1.xml'],
    before
      .replaceAll('$A$1:$A$3', '$B$1:$B$4')
      .replace('Data!$C$9', 'Data!$D$10')
      .replace('Data!$B$2<', 'Data!$C$2<'),
  );
  const now = await chartPart();
  other.insertRow(1, []);
  assert.equal(await chartPart(), now);
  sheet.spliceRows(1, 4);
  assert.deepEqual(all(await chartPart(), /<c:f>([^<]*)</g), ['Data!#REF!']);
});

test('two frames with one chart keep one chart', async () => {
  const book = await load(
    drawingFile({
      anchors: anchor(chartFrame(1, 'c')) + anchor(chartFrame(2, 'c'), 8),
      links: [['c', 'chart', 'chart1']],
      parts: { chart1: chart('Sales') },
    }),
  );
  book.worksheets[0].insertRow(2, []);
  const { text } = await saved(book);
  assert.deepEqual(
    Object.keys(text).filter((name) => name.startsWith('xl/charts/chart')),
    ['xl/charts/chart1.xml'],
  );
  assert.match(text['xl/charts/chart1.xml'], /Data!\$A\$1:\$A\$4/);
});

test('a chart with an embedded workbook refers to that one', async () => {
  const book = await load(
    drawingFile({
      anchors: anchor(chartFrame(1, 'c')),
      links: [['c', 'chart', 'chart1']],
      parts: {
        chart1: chart('Sales', '<c:externalData r:id="book"/>'),
        'embeddings/book.xlsx': Uint8Array.of(80, 75, 3, 4),
      },
      below: { chart1: [['book', 'package', 'embeddings/book.xlsx']] },
    }),
  );
  book.worksheets[0].insertRow(1, []);
  const { text } = await saved(book);
  assert.match(text['xl/charts/chart1.xml'], /<c:f>Data!\$A\$1:\$A\$3</);
  assert.deepEqual(places(text[drawing]), ['1,2', '5,8']);
});

test('names, other sheets and odd formulas in a chart stay', async () => {
  for (const formula of [
    'Other!$A$1:$A$3',
    'Total',
    'Data!Total',
    '&quot;A5&quot;',
    '',
    ' ',
    '$A$1:$A$3',
    // Not a formula, but the reader keeps what it finds.
    'Data!<a:b/>$A$1',
  ]) {
    const book = await load(
      drawingFile({
        anchors: anchor(chartFrame(1, 'c')),
        links: [['c', 'chart', 'chart1']],
        parts: { chart1: series(formula) },
      }),
    );
    const { text: before } = await saved(book);
    const written = formula ? `<c:f>${formula.replaceAll('&quot;', '"')}</c:f>` : '<c:f/>';
    assert.ok(before['xl/charts/chart1.xml'].includes(written), formula);
    book.worksheets[0].insertRow(1, []);
    const { text } = await saved(book);
    assert.equal(text['xl/charts/chart1.xml'], before['xl/charts/chart1.xml'], formula);
  }
});

test('kept drawings move like pictures', async () => {
  const one = `<xdr:oneCellAnchor>${corners(1, 5).replace(/<xdr:to>.*/, '')}<xdr:ext cx="900000" cy="900000"/>${shape(3, 'one')}<xdr:clientData/></xdr:oneCellAnchor>`;
  const fixed = `<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="900000" cy="900000"/>${shape(4, 'fixed')}<xdr:clientData/></xdr:absoluteAnchor>`;
  const mode = (editAs, id) =>
    anchor(shape(id, editAs), 6, 5).replace('Anchor>', `Anchor editAs="${editAs}">`);
  const book = await load(
    drawingFile({
      anchors:
        anchor(shape(1, 'both'), 1, 5) +
        mode('oneCell', 2) +
        mode('absolute', 5) +
        mode('twoCell', 6) +
        one +
        fixed,
    }),
  );
  const [sheet] = book.worksheets;
  sheet.insertRow(8, []);
  const result = async () => places((await saved(book)).text[drawing]);
  const start = ['1,5', '5,12', '6,5', '10,11', '6,5', '10,11', '6,5', '10,12', '1,5'];
  assert.deepEqual(await result(), start);
  sheet.insertRow(1, []);
  assert.deepEqual(await result(), [
    '1,6',
    '5,13',
    '6,6',
    '10,12',
    '6,5',
    '10,11',
    '6,6',
    '10,13',
    '1,6',
  ]);
  sheet.spliceColumns(1, 2);
  assert.deepEqual(await result(), [
    '0,6',
    '3,13',
    '4,6',
    '8,12',
    '6,5',
    '10,11',
    '4,6',
    '8,13',
    '0,6',
  ]);
  const { text } = await saved(book);
  assert.match(text[drawing], /<xdr:pos x="0" y="0"\/>/);
  // Another load gives the same.
  assert.equal((await resave((await saved(book)).bytes)).text[drawing], text[drawing]);
});

test('a group with a picture moves as a whole', async () => {
  const book = await load(
    drawingFile({
      anchors:
        anchor(group(3, picture(4, 'one') + shape(5, 'label')), 2, 5) +
        anchor(picture(6, 'one'), 8, 5),
      links: [['one', 'image', '../media/image1.png']],
    }),
  );
  const [sheet] = book.worksheets;
  sheet.insertRow(3, []);
  sheet.insertRow(9, []);
  const { text } = await saved(book);
  assert.match(text[drawing], /<xdr:grpSp>.*Shape 5/);
  assert.deepEqual(places(text[drawing]), ['2,6', '6,13', '8,6', '12,13']);
  const copy = new Workbook();
  copy.model = book.model;
  assert.equal((await saved(copy)).text[drawing], text[drawing]);
  // The group is gone once its picture has changed. The picture still moves.
  sheet.getImages()[0].range.tl.nativeCol = 0;
  sheet.insertRow(1, []);
  const after = (await saved(book)).text[drawing];
  assert.doesNotMatch(after, /grpSp/);
  assert.deepEqual(places(after), ['0,7', '6,14', '8,7', '12,14']);
});

test('a shape with the text of a cell follows it', async () => {
  const linked = (id, link) => shape(id, 'x').replace('textlink=""', `textlink="${link}"`);
  const book = await load(
    drawingFile({
      anchors:
        anchor(linked(1, '$A$2')) +
        anchor(linked(2, "'Other'!$A$2")) +
        anchor(linked(3, 'Data!A2')),
    }),
  );
  const [sheet, other] = book.worksheets;
  const links = async () => all((await saved(book)).text[drawing], /textlink="([^"]*)"/g);
  sheet.insertRow(1, []);
  assert.deepEqual(await links(), ['$A$3', "'Other'!$A$2", 'Data!A3']);
  other.insertRow(1, []);
  assert.deepEqual(await links(), ['$A$3', "'Other'!$A$3", 'Data!A3']);
});

const source = (text) =>
  all(text['xl/pivotCache/pivotCacheDefinition1.xml'], /<(?:worksheetSource|rangeSet) ([^>]*)\/>/g);
const location = (text, n) =>
  /<location ref="([^"]*)"/.exec(text[`xl/pivotTables/pivotTable${n}.xml`])?.[1];

test('a pivot table follows its source and its place', async () => {
  const book = await load(pivotFile());
  const [data, first] = book.worksheets;
  data.insertRow(3, ['North', 1]);
  data.spliceColumns(1, 0, []);
  first.insertRows(1, [[], []]);
  let { text } = await saved(book);
  assert.deepEqual(source(text), ['ref="B1:C5" sheet="Data"']);
  assert.deepEqual([location(text, 1), location(text, 2)], ['A5:B8', 'A3:B6']);
  // Both tables still share one cache.
  assert.equal(Object.keys(text).filter((name) => /pivotCacheDefinition\d/.test(name)).length, 2);
  assert.equal(all(text['xl/workbook.xml'], /<pivotCache cacheId="(\d+)"/g).length, 1);
  assert.ok(text['xl/pivotCache/pivotCacheRecords1.xml'].endsWith(pivotRecords));

  // An edit inside the table leaves its layout alone, so it keeps its size.
  first.insertRow(7, []);
  first.spliceRows(5, 1);
  text = (await saved(book)).text;
  assert.equal(location(text, 1), 'A5:B8');
  // Without its cells there is no table. A source without cells stays, as a file needs one.
  first.spliceRows(4, 6);
  data.spliceRows(1, 9);
  text = (await saved(book)).text;
  assert.equal(text['xl/pivotTables/pivotTable2.xml'], undefined);
  assert.equal(location(text, 1), 'A3:B6');
  assert.deepEqual(source(text), ['ref="B1:C5" sheet="Data"']);
});

test('all ranges of a consolidated pivot table follow', async () => {
  const ranges =
    '<consolidation><pages count="0"/><rangeSets count="3"><rangeSet i1="0" ref="A1:B4" sheet="Data"/><rangeSet i1="1" ref="A1:B4" sheet="First"/><rangeSet i1="2" name="Total"/></rangeSets></consolidation>';
  const book = await load(
    pivotFile({
      parts: {
        pivotTable1: pivotTable('PivotTable1', 7),
        pivotTable2: pivotTable('PivotTable2', 7),
        pivotCacheDefinition1: pivotCache(ranges, 'consolidation'),
        pivotCacheRecords1: pivotRecords,
      },
    }),
  );
  book.getWorksheet('Data').insertRow(1, []);
  assert.deepEqual(source((await saved(book)).text), [
    'i1="0" ref="A2:B5" sheet="Data"',
    'i1="1" ref="A1:B4" sheet="First"',
    'i1="2" name="Total"',
  ]);
});

test('an edit that throws leaves kept content alone', async () => {
  const book = await load(
    drawingFile({
      anchors: anchor(chartFrame(1, 'c')),
      links: [['c', 'chart', 'chart1']],
      parts: { chart1: series(`Data!$A$99+${'1+'.repeat(4090)}1`) },
    }),
  );
  const [sheet] = book.worksheets;
  const { text } = await saved(book);
  assert.throws(() => sheet.insertRow(1, []), RangeError);
  assert.deepEqual((await saved(book)).text, text);
});

test('without the setting kept content stays', async () => {
  const book = await new Workbook().xlsx.load(await pivotFile());
  const { text } = await saved(book);
  const [data, first] = book.worksheets;
  data.insertRow(2, []);
  first.insertRow(1, []);
  const after = (await saved(book)).text;
  for (const name of Object.keys(text).filter((name) => name.startsWith('xl/pivot')))
    assert.equal(after[name], text[name], name);
});

test('a model keeps what an edit needs, and wrong values are refused', async () => {
  const from = await load(pivotFile());
  const book = new Workbook();
  book.adjustReferences = true;
  book.model = structuredClone(from.model);
  book.getWorksheet('Data').insertRow(1, []);
  book.getWorksheet('First').insertRow(1, []);
  const { text } = await saved(book);
  assert.deepEqual(source(text), ['ref="A2:B5" sheet="Data"']);
  assert.equal(location(text, 1), 'A4:B7');

  const sheet = from.getWorksheet('First');
  const slot = (part) => part.content.find((item) => item.slot === 'cells');
  for (const edit of [
    (table) => void (slot(table).role = 'other'),
    (table) => void (slot(table).text = 5),
    (table) => void (slot(table).text = 'A3:'),
    (table) => void (slot(table).attribute = 'a b'),
    (table) => void (slot(table.relationships[0].target).sheet = null),
  ]) {
    const { model } = sheet;
    edit(model.preserved.pivotTables[0]);
    assert.throws(() => (sheet.model = model), TypeError);
  }
});
