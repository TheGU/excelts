import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from 'excelts';

test('cell names compose into ranges and track worksheet identity', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Orders');
  for (const key of ['B2', 'B3', 'C2', 'C3']) sheet.getCell(key).name = 'Totals';
  const cell = sheet.getCell('B2');
  cell.addName('Rate');
  assert.equal(cell.name, 'Totals');
  assert.deepEqual(cell.names, ['Totals', 'Rate']);
  assert.deepEqual(book.definedNames.getRanges('Totals'), {
    name: 'Totals',
    ranges: ['Orders!$B$2:$C$3'],
  });
  sheet.name = "Jan, O'Brien";
  assert.deepEqual(book.definedNames.getRanges('Rate').ranges, ["'Jan, O''Brien'!$B$2"]);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const b2 = copy.getWorksheet().getCell('B2');
  assert.deepEqual(b2.names, ['Totals', 'Rate']);
  b2.removeName('Totals');
  assert.deepEqual(b2.names, ['Rate']);
  assert.deepEqual(copy.getWorksheet().getCell('B3').names, ['Totals']);
  b2.names = ['Cost', 'Tax'];
  assert.deepEqual(b2.names, ['Cost', 'Tax']);
  b2.removeAllNames();
  assert.deepEqual(b2.names, []);
  book.removeWorksheet(sheet.id);
  book.addWorksheet(sheet.name);
  assert.deepEqual(book.definedNames.model, []);
  assert.throws(() => cell.addName('Stale'));
});
test('name model replacement validates fully and sparse range removal leaves surrounding cells', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  book.definedNames.model = [{ name: 'Region', ranges: ['Data!$A$1:$C$1048576'] }];
  book.definedNames.remove('Data!B2', 'Region');
  const prior = book.definedNames.model;
  assert.throws(() => {
    book.definedNames.model = [{ name: 'Bad', ranges: ['Missing!$J$10'] }];
  });
  assert.deepEqual(book.definedNames.model, prior);
  assert.equal(sheet.rowCount, 0);
  assert.deepEqual(book.definedNames.getNames('Data!C1048576'), ['Region']);
  assert.deepEqual(book.definedNames.getNames('Data!B2'), []);
  const bytes = await book.xlsx.writeBuffer();
  await assert.rejects(book.xlsx.load(bytes, { limits: { maxDefinedRanges: 1 } }), {
    code: 'LIMIT',
    limit: 'maxDefinedRanges',
  });
  assert.equal(book.getWorksheet(), sheet);
  const copy = await new Workbook().xlsx.load(bytes, { limits: { maxCells: 1 } });
  assert.deepEqual(copy.definedNames.model, prior);
  assert.equal(copy.getWorksheet().rowCount, 0);
});

test('user names and print names share one workbook part', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Main', { pageSetup: { printArea: 'A1:C5' } });
  book.definedNames.add('Main!A1:B2', 'Inputs');
  const visits = [];
  book.definedNames.forEach((name, cell) => visits.push([name, cell.address]));
  assert.deepEqual(visits, [
    ['Inputs', 'A1'],
    ['Inputs', 'B1'],
    ['Inputs', 'A2'],
    ['Inputs', 'B2'],
  ]);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(copy.getWorksheet().pageSetup.printArea, 'A1:C5');
  assert.deepEqual(copy.getWorksheet().getCell('B2').names, ['Inputs']);
});
