// Arguments ExcelJS 4.4.0 accepts loosely.
import assert from 'node:assert/strict';
import test from 'node:test';
import * as library from '@thegu/excelts';

const { Workbook, ValueType } = library;
const load = async (book) => new Workbook().xlsx.load(await book.xlsx.writeBuffer());

test('table positions follow Array.splice', () => {
  const sheet = new Workbook().addWorksheet('S');
  const table = sheet.addTable({
    name: 'T',
    ref: 'A1',
    columns: [{ name: 'a' }, { name: 'b' }],
    rows: [
      [1, 2],
      [3, 4],
      [5, 6],
    ],
  });
  table.removeRows(1, 99);
  table.addRow([7, 8], 99);
  table.addRow([9, 10], -1);
  table.commit();
  assert.deepEqual(sheet.getColumn(1).values, [, 'a', 1, 9, 7]);
  table.removeRows(-1);
  table.addColumn({ name: 'c' }, ['x', 'y'], 99);
  table.addColumn({ name: 'd' }, [], -1);
  table.commit();
  assert.deepEqual(sheet.getRow(1).values, [, 'a', 'b', 'd', 'c']);
  table.removeColumns(1, 9);
  table.removeRows(0, 999);
  table.commit();
  assert.deepEqual(sheet.getRow(1).values, [, 'a']);
  assert.equal(sheet.getCell('A2').value, null);
  assert.throws(() => table.removeColumns(0, 9), RangeError);
});

test('a numeric table column name becomes its text', async () => {
  const book = new Workbook();
  book.addWorksheet('S').addTable({ name: 'T', ref: 'A1', columns: [{ name: 2020 }], rows: [[1]] });
  const copy = (await load(book)).getWorksheet();
  assert.equal(copy.getCell('A1').value, '2020');
  assert.equal(copy.getTable('T').getColumn(0).name, '2020');
});

test('addresses skip outer blanks', () => {
  const sheet = new Workbook().addWorksheet('S');
  const [first, second] = 'A1, B1'.split(',').map((address) => sheet.getCell(address));
  assert.deepEqual([first.address, second.address], ['A1', 'B1']);
  sheet.mergeCells(' A2:B2 ');
  assert.equal(sheet.getCell('B2').master.address, 'A2');
  assert.throws(() => sheet.getCell('A 1'), RangeError);
});

test('iteration accepts missing options and hidden follows truthiness', () => {
  const sheet = new Workbook().addWorksheet('S');
  sheet.addRow([1]);
  for (const options of [null, undefined, false]) {
    const seen = [];
    sheet.eachRow(options, () => seen.push('sheet'));
    sheet.getRow(1).eachCell(options, () => seen.push('row'));
    sheet.getColumn(1).eachCell(options, () => seen.push('column'));
    assert.deepEqual(seen, ['sheet', 'row', 'column']);
  }
  for (const [input, hidden] of [
    ['true', true],
    ['false', true],
    ['', false],
    [1, true],
    [null, false],
  ]) {
    sheet.getRow(1).hidden = input;
    sheet.getColumn(1).hidden = input;
    assert.deepEqual([sheet.getRow(1).hidden, sheet.getColumn(1).hidden], [hidden, hidden]);
  }
});

test('enums list their names only', () => {
  const cell = new Workbook().addWorksheet('S').getCell('A1');
  cell.value = 1;
  assert.equal(Object.keys(ValueType)[cell.type], 'Number');
  for (const name of [
    'ValueType',
    'FormulaType',
    'DocumentType',
    'ReadingOrder',
    'RelationshipType',
  ])
    assert.ok(Object.keys(library[name]).every((key) => !/^\d/.test(key)));
});

test('an image ID can be given as its text', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('S');
  const id = book.addImage({ base64: 'iVBORw0KGgo=', extension: 'png' });
  assert.equal(book.getImage(String(id)), book.getImage(id));
  sheet.addImage('0', 'A1:B2');
  sheet.addBackgroundImage('0');
  assert.equal(sheet.getImages()[0].imageId, 0);
  assert.equal(sheet.getBackgroundImageId(), 0);
  for (const bad of ['00', 'length', '1', ''])
    assert.throws(() => sheet.addImage(bad, 'A1'), RangeError);
});

test('partial gradients take the schema defaults', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('S');
  const stops = [
    { position: 0, color: { argb: 'FF000000' } },
    { position: 1, color: { argb: 'FFFFFFFF' } },
  ];
  for (const [address, fill] of [
    ['A1', { gradient: 'angle', stops }],
    ['A2', { stops }],
    ['A3', { gradient: 'path', center: {}, stops }],
  ])
    sheet.getCell(address).fill = { type: 'gradient', ...fill };
  const copy = (await load(book)).getWorksheet();
  for (const address of ['A1', 'A2']) {
    assert.equal(copy.getCell(address).fill.gradient, 'angle');
    assert.equal(copy.getCell(address).fill.degree, 0);
  }
  assert.deepEqual(copy.getCell('A3').fill.center, { left: 0, top: 0 });
});

test('loose font, alignment and color values', async () => {
  const book = new Workbook();
  const cell = book.addWorksheet('S').getCell('A1');
  cell.value = 1;
  cell.font = { bold: 'true', italic: 'false', size: 0, color: { tint: 0.5 } };
  cell.alignment = { wrapText: 'true' };
  cell.border = { top: { style: 'thin', color: { argb: '' } } };
  const copy = (await load(book)).getWorksheet().getCell('A1');
  assert.equal(copy.font.bold, true);
  assert.ok(!copy.font.italic);
  assert.equal(copy.font.size, undefined);
  assert.equal(copy.alignment.wrapText, true);
  assert.equal(copy.border.top.style, 'thin');
  assert.equal(copy.border.top.color?.argb, undefined);
});

test('pictures may omit the start and have no extent', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('S');
  const id = book.addImage({ base64: 'iVBORw0KGgo=', extension: 'png' });
  sheet.addImage(id, { ext: { width: 10, height: 10 } });
  sheet.addImage(id, { tl: { col: 1, row: 1 }, ext: { width: 0, height: 10 } });
  sheet.addImage(id, { tl: { col: 2, row: 2 }, br: { col: 2, row: 2 } });
  const images = (await load(book)).getWorksheet().getImages();
  assert.deepEqual([images[0].range.tl.col, images[0].range.tl.row], [0, 0]);
  assert.deepEqual(images[1].range.ext, { width: 0, height: 10 });
  assert.deepEqual([images[2].range.br.col, images[2].range.br.row], [2, 2]);
  assert.throws(() => sheet.addImage(id, { ext: { width: -1, height: 1 } }), RangeError);
  assert.throws(
    () => sheet.addImage(id, { tl: { col: 2, row: 2 }, br: { col: 1, row: 3 } }),
    RangeError,
  );
});

test('the default page orientation is kept', async () => {
  const book = new Workbook();
  book.addWorksheet('S', { pageSetup: { orientation: 'default' } });
  assert.equal((await load(book)).getWorksheet().pageSetup.orientation, 'default');
});
