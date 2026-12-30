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
const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

const freshTemplate = () => ({ nested: { list: ['seed'] }, marker: 'initial' });
async function exercise(Lib) {
  const book = new Lib.Workbook();
  const sheet = book.addWorksheet('Data');
  const matrix = book.definedNames.getMatrix('Templated');
  // Existing points keep their original contents when a template is installed.
  matrix.addCell('Data!Z1');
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
    ['initial', 'initial', undefined, undefined, undefined, undefined, undefined],
  );
  matrix.addCell('Data!G1');
  assert.deepEqual(matrix.findCell('Data!G1').nested.list, ['seed', 'later']);
  assert.equal(matrix.findCell('Data!G1').marker, 'changed');

  // Both public named-range entry points copy the template into newly covered
  // cells. Each record, including its nested objects, is independent.
  const viaAdd = book.definedNames.getMatrix('ViaAdd');
  viaAdd.template = freshTemplate();
  book.definedNames.add('Data!J1:K2', 'ViaAdd');
  const addFirst = viaAdd.findCell('Data!J1');
  const addSecond = viaAdd.findCell('Data!K1');
  addFirst.nested.list.push('J1 only');
  assert.deepEqual(addSecond.nested.list, ['seed']);
  assert.deepEqual(viaAdd.findCell('Data!J2').nested.list, ['seed']);
  viaAdd.template.nested.list.push('template later');
  assert.deepEqual(addSecond.nested.list, ['seed']);
  book.definedNames.add('Data!K2:K3', 'ViaAdd');
  assert.deepEqual(viaAdd.findCell('Data!K2').nested.list, ['seed']);
  assert.deepEqual(viaAdd.findCell('Data!K3').nested.list, ['seed', 'template later']);

  const viaAddEx = book.definedNames.getMatrix('ViaAddEx');
  viaAddEx.template = freshTemplate();
  book.definedNames.addEx(
    { sheetName: 'Data', top: 1, left: 12, bottom: 2, right: 13 },
    'ViaAddEx',
  );
  const exFirst = viaAddEx.findCell('Data!L1');
  exFirst.nested.list.push('L1 only');
  assert.deepEqual(viaAddEx.findCell('Data!M1').nested.list, ['seed']);
  assert.deepEqual(viaAddEx.findCell('Data!L2').nested.list, ['seed']);
  viaAddEx.template.marker = 'changed later';
  assert.equal(viaAddEx.findCell('Data!M1').marker, 'initial');

  // Point insertion and direct cell access still use the template; the earlier
  // point does not acquire it retroactively.
  assert.equal(matrix.findCell('Data!Z1').nested, undefined);
  assert.deepEqual(matrix.getCell('Data!AA1').nested.list, ['seed', 'later']);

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

  return book.xlsx.writeBuffer();
}

function check(book) {
  const names = book.definedNames;
  const observed = {};
  for (const name of Object.keys(names.matrixMap).sort()) {
    const matrix = names.getMatrix(name);
    assert.equal(matrix.template, undefined, 'template metadata is not serialized');
    observed[name] = matrix.map((cell) => {
      assert.deepEqual(
        Object.keys(cell)
          .filter((key) => key !== '$col$row')
          .sort(),
        ['address', 'col', 'row', 'sheetName'],
      );
      return cell.address;
    });
  }
  assert.deepEqual(observed.ViaAdd, ['K2', 'L2', 'K3', 'L3', 'L4']);
  assert.deepEqual(observed.ViaAddEx, ['M2', 'N2', 'M3', 'N3']);
  assert.ok(observed.Templated.length > 0);
  assert.equal(book.getWorksheet('Data').rowCount, 0);
  return observed;
}

let expected;
let transfers = 0;
let secondReads = 0;
for (const Writer of libraries) {
  const bytes = await exercise(Writer);
  for (const Reader of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    const observed = check(copy);
    expected ??= observed;
    assert.deepEqual(observed, expected);
    transfers++;
    const second = await copy.xlsx.writeBuffer();
    for (const Next of libraries) {
      assert.deepEqual(check(await new Next.Workbook().xlsx.load(second)), expected);
      secondReads++;
    }
  }
}
console.log(
  `Verified matrix templates across ${transfers} transfers and ${secondReads} second reads`,
);
