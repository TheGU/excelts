import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { Workbook } from 'excelts';
import { report, snapshot } from './fixture.mjs';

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
