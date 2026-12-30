import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook, stream } from '@thegu/excelts';
import { strFromU8, strToU8, zipSync, unzipSync } from 'fflate';

test('worksheet range lookups use the first written address without allocating the far endpoint', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet('Grid');
  for (const [ref, first] of [
    ['B2:C3', 'B2'],
    ['$C$3:$B2', 'C3'],
    ['D1:A1', 'D1'],
    ['F8:F8', 'F8'],
    ['a1:XFD1048576', 'A1'],
  ]) {
    assert.equal(sheet.findCell(ref), undefined);
    assert.equal(sheet.findCell(first), undefined);
    const cell = sheet.getCell(ref);
    assert.equal(cell.address, first);
    assert.equal(sheet.getCell(first), cell);
    assert.equal(sheet.findCell(ref), cell);
    cell.value = first;
  }
  assert.equal(sheet.rowCount, 8);
  assert.equal(sheet.actualRowCount, 4);
  assert.equal(sheet.columnCount, 6);
  assert.equal(sheet.findCell('XFD1048576'), undefined);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(copy.getWorksheet().getCell('C3:B2').value, 'C3');
  assert.equal(copy.getWorksheet().getCell('B2:C3').value, 'B2');
});

test('both endpoints must be local A1 references before lookup or allocation', () => {
  const sheet = new Workbook().addWorksheet('Grid');
  for (const bad of [
    'A1:',
    ':C3',
    'B2:C3:D4',
    'A0:C1',
    'B2:A01',
    'B2:XFE1',
    'B2:C1048577',
    'B2:Grid!C3',
    'Grid!A1:A2',
    "'Grid'!A1:B2",
  ]) {
    assert.throws(() => sheet.getCell(bad), RangeError, bad);
    assert.throws(() => sheet.findCell(bad), RangeError, bad);
  }
  assert.equal(sheet.rowCount, 0);
  // ExcelJS skips blanks around each corner.
  assert.equal(sheet.getCell('B2: C3').address, 'B2');
});

test('streaming range lookups check the selected row against the commit boundary', async () => {
  const writer = new stream.xlsx.WorkbookWriter();
  const sheet = writer.addWorksheet('Grid');
  sheet.getCell('A1:XFD1048576').value = 'first';
  sheet.getRow(1).commit();
  assert.throws(() => sheet.getCell('A1:B2'));
  assert.equal(sheet.findCell('A1:B2'), undefined);
  sheet.getCell('C2:A1').value = 'last';
  await writer.commit();
  const saved = await new Workbook().xlsx.load(writer.stream.read());
  assert.equal(saved.getWorksheet().getCell('C2').value, 'last');
  assert.equal(saved.getWorksheet().getCell('A1').value, 'first');
});

test('a range link reaches its cells on import and cannot replace a direct merge address', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet('Links');
  sheet.getCell('A1').value = { text: 'click', hyperlink: 'https://example.com/' };
  const files = unzipSync(await book.xlsx.writeBuffer());
  const path = 'xl/worksheets/sheet1.xml';
  const xml = strFromU8(files[path]);
  const changed = xml.replace(/(<hyperlink\b[^>]*\bref=")A1"/, '$1A1:B2"');
  assert.notEqual(changed, xml);
  files[path] = strToU8(changed);
  const copy = await new Workbook().xlsx.load(zipSync(files));
  const hyperlink = 'https://example.com/';
  assert.deepEqual(copy.getWorksheet().getCell('A1').value, { text: 'click', hyperlink });
  assert.deepEqual(copy.getWorksheet().getCell('B2').value, { text: '', hyperlink });
  sheet.getCell('B1').merge(sheet.getCell('A1'));
  const model = book.model;
  const follower = model.worksheets[0].rows[0].cells.find((c) => c.address === 'B1');
  assert.equal(follower.master, 'A1');
  follower.master = 'A1:C3';
  assert.throws(() => {
    book.model = model;
  });
  assert.equal(book.getWorksheet(), sheet);
});
