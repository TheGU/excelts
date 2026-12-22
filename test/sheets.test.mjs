import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from 'excelts';

test('sheet order, removal, ID reuse and lookup follow ExcelJS', () => {
  const book = new Workbook();
  const a = book.addWorksheet();
  const b = book.addWorksheet('Notes');
  const c = book.addWorksheet();
  assert.deepEqual([a.name, b.name, c.name], ['sheet1', 'Notes', 'sheet3']);
  assert.equal(book.getWorksheet(2), b);
  assert.throws(() => book.addWorksheet('notes'), /Duplicate/);
  assert.equal(book.removeWorksheet('Notes'), undefined);
  assert.deepEqual(book.worksheets, [a, c]);
  const seen = [];
  book.eachSheet((sheet) => seen.push(sheet));
  assert.deepEqual(seen, [a, c]);
  const d = book.addWorksheet();
  assert.equal(d.id, 2);
  assert.equal(d.name, 'sheet2');
  assert.deepEqual(book.worksheets, [a, c, d]);
  assert.equal(book.getWorksheet(3), c);
  assert.equal(book.removeWorksheet(999), undefined);
});

test('getWorksheet() picks the lowest ID while iteration follows tab order', () => {
  const book = new Workbook();
  const first = book.addWorksheet('First');
  const second = book.addWorksheet('Second');
  const third = book.addWorksheet('Third');
  book.removeWorksheet(first.id);
  assert.equal(book.getWorksheet(), second);
  const fourth = book.addWorksheet('Fourth');
  assert.equal(book.getWorksheet(), fourth);
  const visits = [];
  book.eachSheet((sheet, id) => visits.push([sheet.name, id]));
  assert.deepEqual(visits, [
    [second.name, 2],
    [third.name, 3],
    [fourth.name, 1],
  ]);
  book.removeWorksheet('Fourth');
  book.removeWorksheet(2);
  book.removeWorksheet(3);
  assert.equal(book.getWorksheet(), undefined);
});

test('worksheet creation validates legacy tab colors and retains supplied records', async () => {
  const book = new Workbook();
  const color = { theme: 4, tint: 0.25 };
  book.addWorksheet('Red', 'FFFF0000');
  book.addWorksheet('Blue', { argb: '0000ff' });
  book.addWorksheet('Theme', color);
  book.addWorksheet('Indexed', { indexed: 5 });
  color.theme = 2;
  const expected = [
    { argb: 'FFFF0000' },
    { argb: 'FF0000FF' },
    { theme: 2, tint: 0.25 },
    { indexed: 5 },
  ];
  assert.deepEqual(
    book.worksheets.map((s) => s.properties.tabColor),
    [expected[0], { argb: '0000ff' }, color, expected[3]],
  );
  const loaded = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(
    loaded.worksheets.map((s) => s.properties.tabColor),
    expected,
  );
  for (const invalid of ['xyz', { argb: 'FFFF0000', indexed: 3 }, { theme: 20 }])
    assert.throws(() => book.addWorksheet('Bad', invalid), RangeError);
  assert.equal(book.nextId, 5);
});

test('initial filters use the same validation and editable endpoints as worksheet assignments', async () => {
  const book = new Workbook();
  const autoFilter = { from: 'B2', to: { row: 4, column: 6 } };
  const sheet = book.addWorksheet('Filtered', { autoFilter, state: 'hidden' });
  book.addWorksheet('Other', { autoFilter: 'A1:C2' });
  assert.deepEqual(sheet.autoFilter, autoFilter);
  sheet.autoFilter.to.row = 6;
  assert.throws(() => book.addWorksheet('Bad', { autoFilter: 'Z5:A1' }), RangeError);
  assert.equal(book.nextId, 3);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(copy.getWorksheet('Filtered').autoFilter, 'B2:F6');
  assert.equal(copy.getWorksheet('Filtered').state, 'hidden');
  assert.equal(copy.getWorksheet('Other').autoFilter, 'A1:C2');
});

test('editable tab positions preserve ID lookup and use ID order to break ties', async () => {
  const book = new Workbook();
  const a = book.addWorksheet('A');
  book.addWorksheet('B');
  const c = book.addWorksheet('C');
  book.removeWorksheet('B');
  const d = book.addWorksheet('D');
  const order = () => book.worksheets.map((s) => [s.id, s.orderNo]);
  assert.deepEqual(order(), [
    [1, 1],
    [3, 3],
    [2, 4],
  ]);
  c.orderNo = -1;
  d.orderNo = 0.5;
  assert.deepEqual(order(), [
    [3, -1],
    [2, 0.5],
    [1, 1],
  ]);
  assert.equal(book.getWorksheet(), a);
  assert.equal(book.getWorksheet(2), d);
  assert.equal(book.getWorksheet('C'), c);
  const visits = [];
  book.eachSheet((s, id) => visits.push([s.name, id]));
  assert.deepEqual(visits, [
    ['C', 3],
    ['D', 2],
    ['A', 1],
  ]);
  a.orderNo = c.orderNo = d.orderNo = 7;
  assert.deepEqual(order(), [
    [1, 7],
    [2, 7],
    [3, 7],
  ]);
  const csv = await book.csv.read(
    (async function* () {
      yield 'value';
    })(),
    { sheetName: 'CSV' },
  );
  assert.equal(csv.orderNo, 8);
  book.removeWorksheet(csv.id);
  assert.equal(book.addWorksheet('Last').orderNo, 8);
});

test('tab order survives export with its sheet-scoped print settings and names', async () => {
  const book = new Workbook();
  book.addWorksheet('First').addRow(['one']);
  const second = book.addWorksheet('Second');
  second.addRow(['two']);
  second.getCell('A1').name = 'Amount';
  second.pageSetup = { printArea: 'A1:C8', printTitlesRow: '1:2' };
  second.orderNo = 0;
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(
    copy.worksheets.map((s) => [s.id, s.orderNo, s.getCell('A1').value]),
    [
      [2, 0, 'two'],
      [1, 1, 'one'],
    ],
  );
  assert.equal(copy.getWorksheet().pageSetup.printArea, undefined);
  assert.equal(copy.getWorksheet(2).pageSetup.printArea, 'A1:C8');
  assert.equal(copy.getWorksheet(2).pageSetup.printTitlesRow, '1:2');
  assert.equal(copy.getWorksheet(2).getCell('A1').name, 'Amount');
  assert.equal(copy.addWorksheet().orderNo, 2);
});

test('invalid worksheet order writes leave tab order unchanged', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('One');
  book.addWorksheet('Two');
  for (const value of ['3', undefined, NaN, Infinity, -Infinity, null, Number.MAX_VALUE]) {
    assert.throws(() => {
      sheet.orderNo = value;
    }, RangeError);
    assert.equal(sheet.orderNo, 1);
  }
});

test('properties shallow-copy options, keep live nested edits and detach model snapshots', async () => {
  const book = new Workbook();
  const input = {
    defaultRowHeight: 18,
    tabColor: { argb: 'FF0000FF' },
    outlineProperties: { summaryBelow: true, summaryRight: true },
  };
  const sheet = book.addWorksheet('Report', { properties: input });
  input.defaultRowHeight = 20;
  assert.equal(sheet.properties.defaultRowHeight, 18);
  assert.equal(sheet.properties.tabColor, input.tabColor);
  assert.equal(sheet.properties.outlineProperties, input.outlineProperties);
  input.tabColor.argb = '123abc';
  input.outlineProperties.summaryRight = false;
  const saved = book.model;
  assert.equal(saved.worksheets[0].properties.tabColor.argb, 'FF123ABC');
  input.tabColor.argb = 'bad';
  assert.throws(() => book.model, RangeError);
  await assert.rejects(book.xlsx.writeBuffer(), RangeError);
  const copy = new Workbook();
  copy.model = saved;
  saved.worksheets[0].properties.tabColor.argb = 'FFEEEEEE';
  assert.equal(copy.getWorksheet().properties.tabColor.argb, 'FF123ABC');
  assert.equal(copy.getWorksheet().properties.outlineProperties.summaryRight, false);
});

test('direct properties assignment stays live and imported tab colors remain editable', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Report');
  const settings = { ...sheet.properties, tabColor: { argb: 'FF0000FF' } };
  sheet.properties = settings;
  assert.equal(sheet.properties, settings);
  settings.defaultRowHeight = 26;
  const loaded = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const imported = loaded.getWorksheet();
  assert.equal(imported.properties.defaultRowHeight, 26);
  imported.properties.tabColor.argb = 'FF123456';
  const again = await new Workbook().xlsx.load(await loaded.xlsx.writeBuffer());
  assert.equal(again.getWorksheet().properties.tabColor.argb, 'FF123456');
});
