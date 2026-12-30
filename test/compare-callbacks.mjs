// Check the runtime values behind the explicit callback probes in primitive-calls.mjs.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const prefix = process.argv[2];
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const libraries = [ref('exceljs')];
if (!process.argv.includes('--reference')) libraries.push(await import('@thegu/excelts'));

function visits(run) {
  const calls = [];
  run((...args) => calls.push(args));
  return calls;
}
function checkAddress(record) {
  assert.deepEqual(
    [record.sheetName, record.address, record.row, record.col],
    ['Callbacks', 'B3', 3, 2],
  );
  assert.equal(record.worksheet, undefined);
  assert.equal(record.toCsvString, undefined);
}

for (const Lib of libraries) {
  const book = new Lib.Workbook();
  const sheet = book.addWorksheet('Callbacks');
  const cell = sheet.getCell('B3');
  cell.value = 4;
  cell.name = 'Metric';
  const row = sheet.getRow(3);
  const column = sheet.getColumn(2);
  for (const [object, method, expected, number] of [
    [book, 'eachSheet', sheet, sheet.id],
    [sheet, 'eachRow', row, 3],
    [row, 'eachCell', cell, 2],
    [column, 'eachCell', cell, 3],
  ]) {
    const calls = visits((visit) => object[method](visit));
    assert.equal(calls.length, 1);
    assert.equal(calls[0][0], expected);
    assert.deepEqual(calls[0].slice(1), [number]);
    if (object === book) continue;
    const all = visits((visit) => object[method]({ includeEmpty: true }, visit));
    assert.deepEqual(
      all.map((args) => args.slice(1)),
      Array.from({ length: number }, (_, i) => [i + 1]),
    );
    assert.equal(all.at(-1)[0], expected);
  }
  const matrix = book.definedNames.getMatrix('Metric');
  const entries = visits((visit) => matrix.forEach(visit));
  assert.equal(entries.length, 1);
  checkAddress(entries[0][0]);
  assert.deepEqual(entries[0].slice(1), [3, 2]);
  assert.deepEqual(
    matrix.map((...args) => {
      assert.equal(args.length, 1);
      checkAddress(args[0]);
      return args[0].address;
    }),
    ['B3'],
  );
  const names = visits((visit) => book.definedNames.forEach(visit));
  assert.equal(names.length, 1);
  assert.equal(names[0].length, 2);
  assert.equal(names[0][0], 'Metric');
  checkAddress(names[0][1]);
  const coords = [];
  sheet.fillFormula('C3:D3', 'B3+1', (...args) => {
    coords.push(args);
    return args[1] + 2;
  });
  assert.deepEqual(coords, [
    [3, 3],
    [3, 4],
  ]);
  assert.equal(sheet.getCell('D3').result, 6);
}
console.log('Verified row, cell, sheet, formula, matrix and name callback arguments');
