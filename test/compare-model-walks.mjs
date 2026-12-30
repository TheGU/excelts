// Compare live sparse walks while callbacks replace worksheet.model.
// Usage: node test/compare-model-walks.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const writers = ExcelTS
  ? [
      ['ExcelJS', ExcelJS],
      ['ExcelTS', ExcelTS],
    ]
  : [['ExcelJS', ExcelJS]];
const readers = writers;

const cases = ['row', 'worksheet', 'column'].flatMap((axis) =>
  [false, true].flatMap((includeEmpty) =>
    ['same', 'shorter', 'longer', 'shifted'].map((bounds) => ({ axis, includeEmpty, bounds })),
  ),
);

function put(sheet, axis, bounds, replacement) {
  const rows = { same: [1, 3, 5], shorter: [1, 3], longer: [1, 3, 5, 7], shifted: [1, 2, 4, 6] }[
    bounds
  ];
  const values = replacement ? 'ABCDEFG' : 'abcdefg';
  for (let i = 0; i < rows.length; i++) {
    if (axis === 'row') sheet.getRow(1).getCell(rows[i]).value = values[rows[i] - 1];
    else sheet.getCell(rows[i], 1).value = values[rows[i] - 1];
  }
}

function snapshot(sheet, axis) {
  const out = [];
  if (axis === 'row') {
    for (let col = 1; col <= 8; col++) out.push(sheet.findRow(1)?.findCell(col)?.value ?? null);
  } else {
    for (let row = 1; row <= 8; row++) out.push(sheet.findRow(row)?.findCell(1)?.value ?? null);
  }
  return out;
}

function apply(book, testCase) {
  const { axis, bounds, includeEmpty } = testCase;
  const sheet = book.getWorksheet('Walk');
  const replacementBook = new book.constructor();
  const replacement = replacementBook.addWorksheet('Walk');
  put(sheet, axis, 'same', false);
  put(replacement, axis, bounds, true);
  const saved = sheet.getRow(axis === 'row' ? 1 : 3);
  const savedCell = saved.getCell(axis === 'row' ? 3 : 1);
  const walk = (visit) => {
    if (axis === 'row') sheet.getRow(1).eachCell({ includeEmpty }, visit);
    else if (axis === 'column') sheet.getColumn(1).eachCell({ includeEmpty }, visit);
    else sheet.eachRow({ includeEmpty }, (row, index) => visit(row.getCell(1), index));
  };
  const visited = [];
  const nested = [];
  walk((cell, index) => {
    visited.push([index, cell.value]);
    if (index !== 1) return;
    sheet.model = replacement.model;
    walk((current, n) => nested.push([n, current.value]));
  });
  assert.equal(saved.getCell(savedCell.col), savedCell);
  assert.notEqual(sheet.findRow(saved.number), saved);
  return { visited, nested, saved: savedCell.value, values: snapshot(sheet, axis) };
}

async function run([writerName, Writer], testCase, expected) {
  const book = new Writer.Workbook();
  book.addWorksheet('Walk');
  const result = apply(book, testCase);
  const label = `${testCase.axis} ${testCase.bounds}, includeEmpty=${testCase.includeEmpty}: ${writerName}`;
  assert.deepEqual(result, expected, label);
  const bytes = await book.xlsx.writeBuffer();
  for (const [readerName, Reader] of readers) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    assert.deepEqual(
      snapshot(copy.getWorksheet('Walk'), testCase.axis),
      expected.values,
      `${label}, ${readerName} reader`,
    );
  }
}

for (const testCase of cases) {
  const book = new ExcelJS.Workbook();
  book.addWorksheet('Walk');
  const expected = apply(book, testCase);
  for (const writer of writers) await run(writer, testCase, expected);
}
console.log(
  `Verified ${cases.length} worksheet model replacement walks across ${cases.length * writers.length ** 2} XLSX transfers`,
);
