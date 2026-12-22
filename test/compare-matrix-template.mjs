#!/usr/bin/env node
// Compare CellMatrix template copying, edits, and XLSX transfer behavior.
// Usage: node test/compare-matrix-template.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : await import('excelts');
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

const freshTemplate = () => ({ nested: { list: ['seed'] }, marker: 'initial' });
async function exercise(Lib) {
  const book = new Lib.Workbook();
  const sheet = book.addWorksheet('Data');
  const matrix = book.definedNames.getMatrix('Templated');
  matrix.template = freshTemplate();

  matrix.addCell('Data!A1');
  const added = matrix.findCell('Data!A1');
  assert.deepEqual(added.nested, { list: ['seed'] });
  assert.notEqual(added.nested, matrix.template.nested);
  added.nested.list.push('local');
  assert.deepEqual(matrix.getCell('Data!A1').nested.list, ['seed', 'local']);

  const got = matrix.getCell('Data!B1');
  matrix.template.nested.list.push('later');
  matrix.template.marker = 'changed';
  assert.deepEqual(got.nested.list, ['seed']);
  assert.equal(got.marker, 'initial');
  const at = matrix.getCellAt('Data', 1, 3);
  assert.equal(at.nested, undefined);
  matrix.addCell('Data!D1:F1');
  assert.equal(matrix.findCell('Data!E1').nested, undefined, 'ranges skip the point template');
  assert.equal(matrix.sheets.Data[1][1], added);
  assert.deepEqual(
    matrix.map((cell) => cell.marker),
    ['initial', 'initial', undefined, undefined, undefined, undefined],
  );
  matrix.addCell('Data!G1');
  assert.deepEqual(matrix.findCell('Data!G1').nested.list, ['seed', 'later']);
  assert.equal(matrix.findCell('Data!G1').marker, 'changed');

  book.definedNames.add('Data!H1', 'FromName');
  const fromName = book.definedNames.getMatrix('FromName');
  fromName.template = freshTemplate();
  book.definedNames.add('Data!I1', 'FromName');
  assert.deepEqual(fromName.findCell('Data!I1').nested, { list: ['seed'] });

  book.definedNames.spliceRows('Data', 1, 0, 1);
  assert.deepEqual(matrix.findCell('Data!A2').nested.list, ['seed', 'local']);
  book.definedNames.spliceColumns('Data', 1, 0, 1);
  assert.deepEqual(matrix.findCell('Data!B2').nested.list, ['seed', 'local']);
  const beforeRemove = matrix.findCell('Data!B2');
  matrix.removeCellEx({ sheetName: 'Data', row: 2, col: 2, address: 'B2' });
  matrix.addCell('Data!B2');
  assert.notEqual(matrix.findCell('Data!B2'), beforeRemove);
  assert.deepEqual(matrix.findCell('Data!B2').nested.list, ['seed', 'later']);
  const mapped = matrix.map((cell) => cell.address).sort();
  assert.ok(mapped.includes('B2'));
  assert.equal(sheet.rowCount, 0, 'matrix reads do not allocate worksheet rows');

  const bytes = await book.xlsx.writeBuffer();
  return { bytes };
}

let expected;
for (const Writer of libraries) {
  const { bytes } = await exercise(Writer);
  for (const Reader of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    const matrix = copy.definedNames.getMatrix('Templated');
    const observed = {
      names: Object.keys(copy.definedNames.matrixMap).sort(),
      template: matrix.template,
      mapped: matrix.map((cell) => ({
        address: cell.address,
        keys: Object.keys(cell)
          .filter((key) => key !== '$col$row')
          .sort(),
      })),
    };
    assert.equal(observed.names.includes('Templated'), true);
    assert.equal(observed.template, undefined, 'template metadata is not serialized');
    assert.ok(observed.mapped.length > 0);
    for (const cell of observed.mapped) {
      assert.deepEqual(cell.keys, ['address', 'col', 'row', 'sheetName']);
    }
    if (expected) assert.deepEqual(observed, expected);
    expected = observed;
  }
}
console.log(`Verified matrix template copies and XLSX transfers (${libraries.length ** 2})`);
