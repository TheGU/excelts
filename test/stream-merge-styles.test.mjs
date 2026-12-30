import assert from 'node:assert/strict';
import test from 'node:test';
import { strFromU8, unzipSync } from 'fflate';
import { Workbook, stream } from '@thegu/excelts';

const Writer = stream.xlsx.WorkbookWriter;
const addresses = (xml) => [...xml.matchAll(/<c r="([A-Z]+\d+)" s="\d+"/g)].map((m) => m[1]);
function make(options = {}) {
  const book = new Writer({ useStyles: true, ...options });
  const sheet = book.addWorksheet();
  sheet.getCell('B2').value = 'head';
  sheet.getCell('B2').font = { italic: true };
  sheet.mergeCells('B2:D5');
  return { book, sheet };
}
const first = ['B2', 'C2', 'D2', 'B3', 'C3', 'D3'];
const all = [...first, 'B4', 'C4', 'D4', 'B5', 'C5', 'D5'];

test('stream commits emit projected rows in order and cover gaps and the untouched tail exactly once', async () => {
  const { book, sheet } = make();
  const through = sheet.getRow(3);
  through.commit();
  assert.deepEqual(addresses(strFromU8(sheet.stream.toBuffer())), first);
  assert.equal(sheet.allocatedRows().length, 0);
  assert.equal(sheet.findCell('D3'), undefined);
  through.commit();
  assert.deepEqual(addresses(strFromU8(sheet.stream.toBuffer())), first);
  sheet.getCell('D5').style = { font: { bold: true } };
  sheet.getCell('A7').value = 'after';
  sheet.getRow(7).commit();
  assert.deepEqual(addresses(strFromU8(sheet.stream.toBuffer())), all);
  assert.equal(sheet.findRow(4), undefined);
  assert.equal(sheet.allocatedRows().length, 0);
  await book.commit();
  const bytes = book.stream.read();
  const xml = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
  assert.deepEqual(addresses(xml), all);
  assert.deepEqual(
    [...xml.matchAll(/<row r="(\d+)"/g)].map((m) => +m[1]),
    [2, 3, 4, 5, 7],
  );
  const tab = (await new Workbook().xlsx.load(bytes)).getWorksheet();
  assert.equal(tab.findCell('C4').font.italic, true);
  assert.equal(tab.findCell('D5').font.bold, true);
  assert.equal(tab.findCell('A7').value, 'after');
});

test('closing a sheet after committing just the master emits the remaining independent styles', async () => {
  const writer = new Writer({ useStyles: true });
  const sheet = writer.addWorksheet();
  sheet.getColumn(3).numFmt = '0.00';
  sheet.getRow(4).font = { bold: true };
  sheet.getCell('B2').value = 'head';
  sheet.mergeCellsWithoutStyle('B2:D5');
  sheet.getRow(2).commit();
  sheet.commit();
  await writer.commit();
  const bytes = writer.stream.read();
  assert.deepEqual(addresses(strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml'])), [
    'C2',
    'C3',
    'B4',
    'C4',
    'D4',
    'C5',
  ]);
  const tab = (await new Workbook().xlsx.load(bytes)).getWorksheet();
  assert.equal(tab.findCell('C4').numFmt, '0.00');
  assert.equal(tab.findCell('C4').font.bold, true);
});

test('only committed implicit positions consume the streaming style budget', async () => {
  assert.throws(() => new Writer({ maxImplicitStyleCells: -1 }), RangeError);
  const { book, sheet } = make({ maxImplicitStyleCells: 5 });
  sheet.getRow(3).commit();
  assert.equal(sheet.findRow(2), undefined);
  await assert.rejects(book.commit(), /implicit.*style/i);
  assert.equal(book.stream.destroyed, true);
  assert.equal(sheet.stream.toBuffer(), null);
  assert.throws(() => sheet.getRow(6), /committed/i);
  const exact = make({ maxImplicitStyleCells: 11 });
  exact.sheet.getRow(3).commit();
  await exact.book.commit();
  assert.deepEqual(
    addresses(strFromU8(unzipSync(exact.book.stream.read())['xl/worksheets/sheet1.xml'])),
    all,
  );
  const plain = make({ useStyles: false, maxImplicitStyleCells: 0 });
  await plain.book.commit();
  assert.deepEqual(
    addresses(strFromU8(unzipSync(plain.book.stream.read())['xl/worksheets/sheet1.xml'])),
    [],
  );
});

test('a full-height merge commits a small prefix without touching future rows', async () => {
  const writer = new Writer({ useStyles: true, maxImplicitStyleCells: 3 });
  const sheet = writer.addWorksheet();
  sheet.getCell('A1').font = { bold: true };
  sheet.mergeCells('A1:B1048576');
  sheet.getRow(2).commit();
  assert.deepEqual(addresses(strFromU8(sheet.stream.toBuffer())), ['A1', 'B1', 'A2', 'B2']);
  assert.equal(sheet.allocatedRows().length, 0);
  assert.throws(() => sheet.getRow(3).commit(), /implicit.*style/i);
  await assert.rejects(writer.commit(), /implicit.*style/i);
});
