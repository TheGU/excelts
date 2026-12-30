#!/usr/bin/env node
// Compare the public Column conversion helpers on ExcelJS and ExcelTS.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!referenceOnly) libraries.push(await import('@thegu/excelts'));

function makeColumns(Lib) {
  const worksheet = new Lib.Workbook().addWorksheet('Columns');
  for (const number of [2, 3, 5]) {
    worksheet.getColumn(number).width = 15;
    worksheet.getColumn(number).font = { bold: true };
  }
  worksheet.getColumn(6).hidden = true;
  worksheet.getColumn(7).hidden = true;
  return worksheet;
}

for (const Lib of libraries) {
  const worksheet = makeColumns(Lib);
  const Column = worksheet.getColumn(1).constructor;
  const model = Column.toModel(worksheet.columns);
  assert.deepEqual(
    model.map(({ min, max, width, isCustomWidth, hidden }) => ({
      min,
      max,
      width,
      isCustomWidth,
      hidden,
    })),
    [
      { min: 2, max: 3, width: 15, isCustomWidth: true, hidden: false },
      { min: 5, max: 5, width: 15, isCustomWidth: true, hidden: false },
      { min: 6, max: 6, width: 9, isCustomWidth: false, hidden: true },
      { min: 7, max: 7, width: 9, isCustomWidth: false, hidden: true },
    ],
  );
  assert.ok(model.every((range) => range.outlineLevel === 0 && range.collapsed === false));
  assert.equal(model[0].style, worksheet.getColumn(2).style);
  assert.equal(model[0].style.font.bold, true);
  assert.equal(Column.toModel([]), undefined);
  assert.equal(Column.toModel(undefined), undefined);

  const style = { font: { bold: true } };
  const reversed = [
    { min: 6, max: 7, width: 9, style: {}, isCustomWidth: false, hidden: true },
    { min: 5, max: 5, width: 15, style, isCustomWidth: true, hidden: false },
    { min: 2, max: 3, width: 15, style, isCustomWidth: true, hidden: false },
  ];
  const originalOrder = reversed.slice();
  const result = Column.fromModel(worksheet, reversed);
  assert.ok(result);
  assert.deepEqual(
    result.map((column) => column.number),
    [1, 2, 3, 4, 5, 6, 7],
  );
  assert.deepEqual(
    result.map((column) => column.width),
    [undefined, 15, 15, undefined, 15, 9, 9],
  );
  assert.equal(result[1].style, result[2].style);
  assert.equal(result[1].style, style);
  assert.equal(result[4].style, style);
  assert.equal(result[5].hidden, true);
  assert.equal(result[6].hidden, true);
  assert.ok(result.every((column) => column.worksheet === worksheet));
  assert.notEqual(result, worksheet.columns);
  assert.notEqual(worksheet.columns[1], result[1]);
  if (Lib === ExcelJS) {
    assert.deepEqual(
      reversed.map(({ min }) => min),
      [2, 5, 6],
    );
  } else {
    assert.deepEqual(reversed, originalOrder);
  }
  assert.equal(Column.fromModel(worksheet, []), null);
  assert.equal(Column.fromModel(worksheet, undefined), null);
}

console.log(
  'Verified compressed ranges and expansion on ' + libraries.length + ' implementation(s)',
);
