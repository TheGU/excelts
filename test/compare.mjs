import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { Workbook } from 'excelts';
import { datedReport, editedReport, report, snapshot } from './fixture.mjs';

const prefix = process.argv[2];
if (!prefix) throw new Error('Usage: node test/compare.mjs <isolated npm prefix>');
const reference = createRequire(resolve(prefix, 'package.json'));
assert.equal(reference('exceljs/package.json').version, '4.4.0');
const ExcelJS = reference('exceljs');

const expected = report(ExcelJS.Workbook);
const actual = report(Workbook);
assert.deepEqual(snapshot(actual), snapshot(expected));
const reopened = new ExcelJS.Workbook();
await reopened.xlsx.load(await actual.xlsx.writeBuffer());
assert.deepEqual(snapshot(reopened), snapshot(expected));
for (const col of [1, 2]) {
  assert.equal(
    reopened.getWorksheet(1).getColumn(col).width,
    expected.getWorksheet(1).getColumn(col).width,
  );
}
console.log('ExcelJS 4.4.0 model and XLSX readback match');

function describeEdits(book) {
  const sheet = book.getWorksheet('Edited');
  const tabs = [];
  book.eachSheet((tab, id) => tabs.push([tab.name, id]));
  const rows = [];
  sheet.eachRow({ includeEmpty: true }, (row, number) => {
    const cells = [];
    row.eachCell({ includeEmpty: true }, (cell, col) => cells.push([col, cell.value]));
    rows.push([number, row.cellCount, row.actualCellCount, cells]);
  });
  return {
    firstById: book.getWorksheet().name,
    tabs,
    rows,
    populated: sheet.actualRowCount,
    columns: [1, 'A', 'B', 'name'].map((key) => {
      const col = sheet.getColumn(key);
      return [col.number, col.letter, col.key, col.width];
    }),
  };
}

const edited = editedReport(Workbook);
const original = editedReport(ExcelJS.Workbook);
assert.deepEqual(describeEdits(edited), describeEdits(original));
const loaded = new ExcelJS.Workbook();
await loaded.xlsx.load(await edited.xlsx.writeBuffer());
assert.deepEqual(snapshot(loaded), snapshot(original));
assert.equal(loaded.getWorksheet('Edited').getColumn(1).width, 23);
assert.equal(loaded.getWorksheet('Edited').getColumn(2).width, 14);
console.log('ExcelJS column, range, replacement, iteration and removal workflows match');

for (const use1904 of [false, true]) {
  const book = datedReport(Workbook, use1904);
  const reference = datedReport(ExcelJS.Workbook, use1904);
  const read = await new ExcelJS.Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(Boolean(read.properties.date1904), use1904);
  assert.deepEqual(snapshot(read), snapshot(reference));
  for (const address of ['A1', 'B1', 'C1']) {
    assert.equal(
      read.getWorksheet().getCell(address).numFmt,
      reference.getWorksheet().getCell(address).numFmt,
    );
  }
}
console.log('ExcelJS date systems and formats match for modern dates');

import { orderReport } from '../examples/report.mjs';
const formatted = await new ExcelJS.Workbook().xlsx.load(await orderReport().xlsx.writeBuffer());
const orders = formatted.getWorksheet('Orders');
assert.equal(orders.getCell('E1').master.address, 'A1');
assert.equal(orders.getCell('A1').font.bold, true);
assert.equal(orders.getCell('A4').fill.fgColor.argb, 'FF087468');
assert.equal(orders.getCell('E10').formula, 'SUM(E5:E9)');
assert.equal(orders.getCell('E10').result, 641.75);
assert.equal(orders.getCell('A12').hyperlink, 'https://github.com/TheGU/excelts');
assert.equal(orders.views[0].ySplit, 4);
console.log('ExcelJS formatted report readback passed');

for (const original of [
  expected,
  editedReport(ExcelJS.Workbook),
  datedReport(ExcelJS.Workbook, false),
  datedReport(ExcelJS.Workbook, true),
]) {
  const imported = await new Workbook().xlsx.load(await original.xlsx.writeBuffer());
  assert.deepEqual(snapshot(imported), snapshot(original));
  const roundTrip = await new ExcelJS.Workbook().xlsx.load(await imported.xlsx.writeBuffer());
  assert.deepEqual(snapshot(roundTrip), snapshot(original));
}
console.log('ExcelJS to ExcelTS to ExcelJS model round trips passed');
