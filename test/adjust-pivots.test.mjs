import assert from 'node:assert/strict';
import { test } from 'node:test';
import { Workbook } from '@thegu/excelts';
import { pivotFile, pivotTable, saved } from './kept-fixture.mjs';

const rows = [
  ['Region', 'Item', 'Volume'],
  ['East', 'Apple', 9000],
  ['West', 'Pear', 5000],
  ['North', 'Apple', 7000],
];
function setup(adjustReferences = true) {
  const book = new Workbook();
  book.adjustReferences = adjustReferences;
  const data = book.addWorksheet('My data');
  data.insertRows(3, rows);
  return { book, data, report: book.addWorksheet('Report') };
}
const options = (extra) => ({
  ref: 'B5',
  source: "'My data'!A3:C6",
  rows: ['Region'],
  values: [{ field: 'Volume' }],
  ...extra,
});
const parts = async (book, name) =>
  Object.entries((await saved(book)).text).flatMap(([path, text]) =>
    path.startsWith('xl/' + name) ? [text] : [],
  );
const source = (text) => /<worksheetSource ([^>]*)\/>/.exec(text)[1];
const location = (text) => /<location ref="([^"]*)"/.exec(text)[1];

test('a new pivot table follows its place and its source', async () => {
  const { book, data, report } = setup();
  const pivot = report.addPivotTable(options());
  report.insertRow(2, []);
  report.spliceColumns(1, 0, [], []);
  assert.equal(pivot.ref, 'D6');
  assert.equal(pivot.source, "'My data'!A3:C6");
  data.insertRow(5, ['South', 'Pear', 1000]);
  data.spliceRows(1, 2);
  data.spliceColumns(1, 0, []);
  assert.equal(pivot.source, "'My data'!B1:D5");
  assert.equal(report.getPivotTables()[0], pivot);
  for (const key of ['ref', 'source', 'name', 'rows'])
    assert.throws(() => (pivot[key] = 'A1'), TypeError);
  assert.throws(() => (pivot.other = 1), TypeError);
  assert.equal(location((await parts(book, 'pivotTables/pivotTable'))[0]), 'D6');
  assert.equal(
    source((await parts(book, 'pivotCache/pivotCacheDefinition'))[0]),
    'ref="B1:D5" sheet="My data"',
  );
  const copy = new Workbook();
  copy.model = book.model;
  assert.deepEqual(copy.getWorksheet('Report').getPivotTables(), [pivot]);
  assert.equal(report.removePivotTable(pivot), true);
  assert.deepEqual(report.getPivotTables(), []);
});

test('a pivot table moves with its filters and keeps its size', async () => {
  const { book, report } = setup();
  // Two filters in rows 4 and 5, a blank row and the body from row 7 on.
  const pivot = report.addPivotTable(options({ ref: 'B7', filters: ['Item', 'Region'], rows: [] }));
  const after = (start, count, ...lines) => {
    report.spliceRows(start, count, ...lines);
    return pivot.ref;
  };
  assert.equal(after(6, 0, []), 'B7');
  assert.equal(after(8, 1), 'B7');
  assert.equal(after(5, 2), 'B7');
  assert.equal(after(3, 1), 'B6');
  // The deleted rows hold the first filter.
  assert.equal(after(1, 3), 'B4');
  report.spliceColumns(1, 2);
  assert.equal(pivot.ref, 'A4');
  assert.equal(location((await parts(book, 'pivotTables/pivotTable'))[0]), 'A4');
  report.spliceRows(1, 5);
  assert.deepEqual(report.getPivotTables(), []);
  assert.equal(report.removePivotTable(pivot), false);
  assert.deepEqual(await parts(book, 'pivot'), []);
});

test('tables and names as a source, and sources without data, stay', async () => {
  const { book, data, report } = setup();
  report.addTable({
    name: 'Sales',
    ref: 'M3',
    columns: [{ name: 'Region' }],
    rows: [['a'], ['b']],
  });
  const named = report.addPivotTable(
    options({ source: { table: 'Sales' }, values: [], ref: 'F5' }),
  );
  const { source: table } = named;
  const ranged = report.addPivotTable(options());
  data.insertRow(1, []);
  report.insertRow(1, []);
  assert.equal(named.ref, 'F6');
  assert.equal(named.source, table);
  assert.equal(ranged.source, "'My data'!A4:C7");
  // Excel needs a header row and a data row.
  data.spliceRows(5, 3);
  assert.equal(ranged.source, "'My data'!A4:C7");
  data.insertRows(5, rows.slice(1));
  assert.equal(ranged.source, "'My data'!A4:C10");
  data.spliceColumns(1, 3);
  assert.equal(ranged.source, "'My data'!A4:C10");
  await assert.rejects(book.xlsx.writeBuffer(), /header text in My data!A4/);
});

test('a pivot table does not leave the sheet', () => {
  const { report } = setup();
  const last = 1048576;
  const pivot = report.addPivotTable(options({ ref: 'B' + (last - 2) }));
  report.insertRow(1, []);
  assert.equal(pivot.ref, 'B' + (last - 1));
  assert.throws(() => report.insertRow(1, []), RangeError);
  assert.equal(pivot.ref, 'B' + (last - 1));
});

test('without the setting a pivot table stays', () => {
  const { data, report } = setup(false);
  const pivot = report.addPivotTable(options());
  data.insertRow(1, []);
  report.insertRow(1, []);
  assert.equal(pivot.ref, 'B5');
  assert.equal(pivot.source, "'My data'!A3:C6");
});

test('a loaded pivot table says the same as its moved markup', async () => {
  const book = await new Workbook().xlsx.load(await pivotFile());
  book.adjustReferences = true;
  const [data, first, second] = book.worksheets;
  const [one] = first.getPivotTables();
  const [two] = second.getPivotTables();
  data.insertRow(3, ['North', 1]);
  data.spliceColumns(1, 0, []);
  first.insertRows(1, [[], []]);
  assert.equal(first.getPivotTables()[0], one);
  assert.deepEqual([one.ref, one.source], ['A5', 'Data!B1:C5']);
  assert.deepEqual([two.ref, two.source], ['A3', 'Data!B1:C5']);
  const again = await new Workbook().xlsx.load((await saved(book)).bytes);
  assert.deepEqual(again.worksheets[1].getPivotTables(), [one]);
  // Its cells count as taken in the new place.
  assert.throws(() => first.addPivotTable(options({ ref: 'A8', name: 'New' })), /overlaps/);
  assert.throws(() => (one.ref = 'A1'), TypeError);
  first.spliceRows(5, 4);
  assert.deepEqual(first.getPivotTables(), []);
  assert.equal(first.removePivotTable(one), false);
  assert.equal(second.removePivotTable(two), true);
});

test('a loaded pivot table keeps room for its filters', async () => {
  // Two filters in rows 1 and 2, a blank row and the body from row 4 on.
  const filtered = (text) =>
    text
      .replace('ref="A3:B6"', 'ref="A4:B7"')
      .replace('firstDataCol="1"/>', 'firstDataCol="1" rowPageCount="2" colPageCount="1"/>');
  const book = await new Workbook().xlsx.load(
    await pivotFile({
      edit(files) {
        const name = 'xl/pivotTables/pivotTable1.xml';
        files[name] = new TextEncoder().encode(filtered(pivotTable('PivotTable1', 7)));
      },
    }),
  );
  book.adjustReferences = true;
  const [, first] = book.worksheets;
  const place = async () => location((await parts(book, 'pivotTables/pivotTable1'))[0]);
  first.insertRow(1, []);
  assert.equal(await place(), 'A5:B8');
  first.spliceRows(1, 3);
  assert.equal(await place(), 'A4:B7');
  const copy = new Workbook();
  copy.adjustReferences = true;
  copy.model = book.model;
  copy.worksheets[1].spliceRows(1, 1);
  assert.equal(location((await parts(copy, 'pivotTables/pivotTable1'))[0]), 'A4:B7');
  for (const change of [
    (pivot) => (pivot.source = 'Data'),
    (pivot) => (pivot.source = 'Data!A1:'),
    (pivot) => (pivot.area = 'A4:'),
  ]) {
    const { model } = first;
    change(model.preserved.pivotTables[0].pivot);
    assert.throws(() => (first.model = model), RangeError);
  }
});
