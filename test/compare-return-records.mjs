#!/usr/bin/env node
// Compare record-shaped return values and missing-key lookups.
// Usage: node test/compare-return-records.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { Readable } from 'node:stream';
import { png } from './image-examples.mjs';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

function check(book) {
  const sheet = book.getWorksheet('Returns');
  const table = sheet.getTable('Inventory');
  assert.equal(sheet.getTables().length, 1);
  assert.equal(sheet.getTables()[0], table);
  assert.equal(table.name, 'Inventory');
  assert.equal(table.getColumn(0).totalsRowFunction, undefined);
  assert.equal(sheet.getTable('Absent'), undefined);
  assert.equal(sheet.getColumnKey('absent'), undefined);
  assert.equal(book.getImage(44), undefined);
  assert.deepEqual(
    sheet
      .getImages()
      .map(({ type, imageId, range }) => [type, imageId, !!range.br, range.ext?.width]),
    [
      ['image', 0, true, undefined],
      ['image', 0, false, 25],
    ],
  );
  const matrix = book.definedNames.getMatrix('Points');
  for (const cell of [
    matrix.getCellAt('Returns', 4, 2),
    matrix.findCellAt('Returns', 4, 2),
    matrix.getCell('Returns!B4'),
    matrix.findCell('Returns!B4'),
  ]) {
    assert.deepEqual([cell.sheetName, cell.address, cell.row, cell.col], ['Returns', 'B4', 4, 2]);
    assert.equal(cell.worksheet, undefined);
    assert.equal(cell.value, undefined);
  }
  assert.deepEqual(book.definedNames.getRanges('Explicit').ranges, ['Returns!$C$6']);
}

for (const Writer of libraries) {
  const book = new Writer.Workbook();
  const sheet = book.addWorksheet('Returns');
  sheet.addTable({
    name: 'Inventory',
    ref: 'A1',
    columns: [{ name: 'Item' }, { name: 'Count' }],
    rows: [['Bolt', 3]],
  });
  const image = book.addImage({ extension: 'png', buffer: png });
  sheet.addImage(image, 'D1:E3');
  sheet.addImage(image, { tl: { col: 6, row: 3 }, ext: { width: 25, height: 20 } });
  const names = book.definedNames;
  const matrix = names.getMatrix('Points');
  assert.equal(matrix.findCellAt('Returns', 4, 2), undefined);
  assert.equal(matrix.findCell('Returns!B4'), undefined);
  matrix.getCellAt('Returns', 4, 2);
  const location = { sheetName: 'Returns', top: 6, bottom: 6, left: 3, right: 3 };
  assert.equal(names.addEx(location, 'Explicit'), undefined);
  check(book);
  const bytes = await book.xlsx.writeBuffer();
  for (const Reader of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    check(copy);
    const saved = await copy.xlsx.writeBuffer();
    for (const Next of libraries) check(await new Next.Workbook().xlsx.load(saved));
  }
  const writer = new Writer.stream.xlsx.WorkbookWriter();
  assert.equal(writer.getImage(44), undefined);
  writer.addWorksheet('Returns').addRow([1]).commit();
  await writer.commit();
  const reader = new Writer.stream.xlsx.WorkbookReader(Readable.from([bytes]), {});
  if (Writer === ExcelJS) assert.equal(reader.getImage, undefined);
  else assert.equal(reader.getImage(44), undefined);

  // Passing a Cell directly is a runtime extension. ExcelJS sees no
  // sheetName on a cell and produces an unqualified workbook reference.
  const direct = new Writer.Workbook();
  const cell = direct.addWorksheet('Returns').getCell('C6');
  assert.equal(direct.definedNames.addEx(cell, 'Direct'), undefined);
  assert.deepEqual(direct.definedNames.getRanges('Direct').ranges, [
    Writer === ExcelJS ? '$C$6' : 'Returns!$C$6',
  ]);
  const output = await direct.xlsx.writeBuffer();
  if (ExcelTS && Writer === ExcelJS)
    assert.deepEqual((await new ExcelTS.Workbook().xlsx.load(output)).definedNames.model, []);
  if (Writer === ExcelTS)
    for (const Reader of libraries)
      assert.deepEqual(
        (await new Reader.Workbook().xlsx.load(output)).definedNames.getNames('Returns!C6'),
        ['Direct'],
      );
}
console.log(
  `Verified table, matrix and defined-name returns across ${libraries.length ** 2} transfers and ${libraries.length ** 3} second saves`,
);
