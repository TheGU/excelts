import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook } from '@thegu/excelts';

function checkOwners(book) {
  const sheet = book.getWorksheet('Renamed');
  assert.equal(sheet.workbook, book);
  assert.equal(sheet.getRow(1).worksheet, sheet);
  assert.equal(sheet.getColumn(1).worksheet, sheet);
  const cell = sheet.getCell('B1');
  assert.equal(cell.worksheet, sheet);
  assert.equal(cell.workbook, book);
  assert.equal(cell.worksheet.name, 'Renamed');
  assert.deepEqual(cell.fullAddress, { sheetName: 'Renamed', address: 'B1', row: 1, col: 2 });
}

test('ownership and visibility persist through replacing rows, renaming and loading', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Original');
  sheet.columns = [{ key: 'id', header: 'ID' }];
  const existing = sheet.getCell('B1');
  sheet.name = 'Renamed';
  assert.equal(existing.fullAddress.sheetName, 'Renamed');
  sheet.getRow(1).values = [1, 2];
  book.addWorksheet('Archive', { state: 'hidden' });
  const other = book.addWorksheet('Private');
  other.state = 'veryHidden';
  assert.equal(book.getWorksheet('Original'), undefined);
  checkOwners(book);
  const loaded = new Workbook();
  loaded.addWorksheet('Renamed');
  await loaded.xlsx.load(await book.xlsx.writeBuffer());
  checkOwners(loaded);
  assert.deepEqual(
    loaded.worksheets.map((s) => s.state),
    ['visible', 'hidden', 'veryHidden'],
  );
});
test('invalid rename and state retain the prior settings', () => {
  const book = new Workbook();
  book.addWorksheet('First');
  const second = book.addWorksheet('Second');
  for (const name of ['first', 'bad:name', '', "'quote"]) {
    assert.throws(() => {
      second.name = name;
    });
    assert.equal(second.name, 'Second');
  }
  assert.throws(() => {
    second.state = 'invisible';
  });
  assert.equal(second.state, 'visible');
  assert.throws(() => {
    second.name = 'SECOND';
  }, /Worksheet name already exists/);
  assert.equal(book.getWorksheet('Second'), second);
  second.name = 'Revised';
  assert.equal(book.getWorksheet('Revised'), second);
});
test('a stale sheet cannot remove a new sheet that reused its ID', async () => {
  const book = new Workbook();
  const old = book.addWorksheet();
  assert.equal(book.nextId, 2);
  old.destroy();
  assert.equal(book.nextId, 1);
  const replacement = book.addWorksheet();
  book.removeWorksheetEx(old);
  assert.equal(book.getWorksheet(), replacement);
  await book.xlsx.load(await book.xlsx.writeBuffer());
  replacement.destroy();
  assert.equal(book.worksheets.length, 1);
});

test('a temporary sheetName label cannot redirect the cell or its defined names', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Source');
  book.addWorksheet('Other');
  const cell = sheet.getCell('B2');
  cell.value = 1;
  assert.equal(cell.sheetName, undefined);
  cell.sheetName = 'Other';
  assert.equal(cell.sheetName, 'Other');
  assert.equal(cell.fullAddress.sheetName, 'Source');
  cell.name = 'Amount';
  assert.deepEqual(book.definedNames.getRanges('Amount').ranges, ['Source!$B$2']);
  sheet.name = 'Renamed';
  assert.equal(cell.sheetName, 'Other');
  assert.equal(cell.fullAddress.sheetName, 'Renamed');
  const restored = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(restored.getWorksheet('Renamed').getCell('B2').sheetName, undefined);
  cell.sheetName = undefined;
  assert.equal(cell.sheetName, undefined);
  assert.equal(cell.worksheet, sheet);
});

test('invalid worksheet selectors cannot remove a sheet or its defined names', async () => {
  const book = new Workbook();
  const first = book.addWorksheet('First');
  const second = book.addWorksheet('Second');
  first.getCell('A1').value = 42;
  first.getCell('A1').name = 'Amount';
  for (const invalid of [
    null,
    false,
    true,
    {},
    [1],
    1n,
    Symbol('First'),
    {
      toString() {
        throw new Error('Selectors must not be coerced');
      },
    },
  ]) {
    book.removeWorksheet(invalid);
    assert.equal(book.getWorksheet(invalid), undefined);
    assert.equal(book.getWorksheet(), first);
    assert.equal(book.getWorksheet(2), second);
    assert.deepEqual(book.definedNames.getRanges('Amount').ranges, ['First!$A$1']);
  }
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(copy.getWorksheet('First').getCell('A1').value, 42);
  assert.equal(copy.getWorksheet('First').getCell('A1').name, 'Amount');
  assert.equal(copy.getWorksheet(undefined), copy.getWorksheet(1));
});
