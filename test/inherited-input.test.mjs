// ExcelJS reads class instances and prototype fields. Object.prototype stays out.
import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook } from 'excelts';

const load = async (book) => new Workbook().xlsx.load(await book.xlsx.writeBuffer());
// Fields that only a class getter or a prototype supplies.
const classed = (fields) => {
  class Record {}
  for (const [key, value] of Object.entries(fields))
    Object.defineProperty(Record.prototype, key, { get: () => value });
  return new Record();
};

test('object rows read getters and inherited fields but nothing from Object.prototype', async () => {
  for (const make of [classed, Object.create]) {
    const book = new Workbook();
    const sheet = book.addWorksheet('S');
    sheet.columns = ['a', 'b', 'constructor', 'toString'].map((key) => ({ key }));
    const row = () => make({ a: 1, b: 'two' });
    assert.deepEqual(sheet.addRow(row()).values, [, 1, 'two']);
    assert.deepEqual(sheet.insertRow(1, row()).values, [, 1, 'two']);
    sheet.getRow(3).values = row();
    assert.deepEqual(sheet.getRow(3).values, [, 1, 'two']);
    sheet.spliceRows(4, 0, row());
    assert.deepEqual(sheet.getRow(4).values, [, 1, 'two']);
    assert.deepEqual(sheet.addRow({}).values, []);
  }
});

test('formula, link and rich text records can be class instances', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('S');
  sheet.getCell('A1').value = classed({ formula: 'B1', result: 3 });
  sheet.getCell('A2').value = classed({ text: 't', hyperlink: 'http://a.example' });
  sheet.getCell('A3').value = classed({ richText: [{ text: 'x' }] });
  sheet.getCell('A4').value = classed({ error: '#N/A' });
  sheet.getCell('A5').value = { formula: 'B9' };
  sheet.getCell('A6').value = classed({ sharedFormula: 'A5', result: 1 });
  sheet.getCell('A7').value = { formula: 5, result: 5 };
  const copy = (await load(book)).getWorksheet();
  assert.deepEqual([copy.getCell('A1').formula, copy.getCell('A1').result], ['B1', 3]);
  assert.equal(copy.getCell('A2').hyperlink, 'http://a.example');
  assert.equal(copy.getCell('A3').text, 'x');
  assert.deepEqual(copy.getCell('A4').value, { error: '#N/A' });
  assert.equal(copy.getCell('A6').formula, 'B10');
  assert.equal(copy.getCell('A7').formula, '5');
});

test('style records can be class instances', async () => {
  const book = new Workbook();
  const cell = book.addWorksheet('S').getCell('A1');
  cell.value = 1;
  const color = { argb: 'FFFF0000' };
  cell.font = classed({ bold: true, size: 14, color: classed(color) });
  cell.fill = classed({ type: 'pattern', pattern: 'solid', fgColor: color });
  cell.border = classed({ top: classed({ style: 'thin' }) });
  cell.alignment = classed({ wrapText: true, horizontal: 'center' });
  cell.protection = classed({ locked: false });
  const copy = (await load(book)).getWorksheet().getCell('A1');
  assert.deepEqual(copy.font, { bold: true, size: 14, color });
  assert.deepEqual(copy.fill, { type: 'pattern', pattern: 'solid', fgColor: color });
  assert.deepEqual(copy.border, { top: { style: 'thin' } });
  assert.deepEqual(copy.alignment, { wrapText: true, horizontal: 'center' });
  assert.equal(copy.protection.locked, false);
});

test('a list of keywords is saved joined with commas', async () => {
  const book = new Workbook();
  book.addWorksheet('S');
  book.keywords = ['a', 'b'];
  assert.equal((await load(book)).keywords, 'a,b');
});

test('rows and sheets can be added as array callbacks', () => {
  const book = new Workbook();
  ['a', 'b'].forEach(book.addWorksheet, book);
  assert.deepEqual(
    book.worksheets.map((sheet) => [sheet.name, sheet.state]),
    [
      ['a', 'visible'],
      ['b', 'visible'],
    ],
  );
  const [sheet] = book.worksheets;
  [[1], [2], [3]].forEach(sheet.addRow, sheet);
  assert.equal(sheet.rowCount, 3);
  for (const style of [true, 0, null, {}]) {
    sheet.addRow([4], style);
    sheet.addRows([[5]], style);
    sheet.insertRow(1, [6], style);
    sheet.insertRows(1, [[7]], style);
  }
  assert.equal(sheet.rowCount, 19);
  book.addWorksheet('c', true);
});

test('sheets, rows, columns and cells take custom fields and replaced methods', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('S');
  const handles = [sheet, sheet.getRow(1), sheet.getColumn(1), sheet.getCell('A1')];
  for (const handle of handles) {
    handle.custom = 'kept';
    assert.equal(handle.custom, 'kept');
  }
  const seen = [];
  sheet.addRow = (values) => seen.push(values);
  sheet.addRow([1]);
  assert.deepEqual(seen, [[1]]);
  // Positions stay read-only.
  for (const [handle, key] of [
    [handles[0], 'id'],
    [handles[1], 'number'],
    [handles[2], 'number'],
    [handles[3], 'row'],
    [handles[3], 'col'],
  ])
    assert.throws(() => (handle[key] = 9), TypeError);
});
