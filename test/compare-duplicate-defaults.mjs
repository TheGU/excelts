// ExcelJS 4.4.0 duplicateRow count defaults and persisted row styles.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const libraries = referenceOnly ? [ExcelJS] : [ExcelJS, ExcelTS];

const cases = [
  [[1], ['One', 'One', 'Three', 'Four']],
  [
    [1, undefined, true],
    ['One', 'One', 'Two', 'Three', 'Four'],
  ],
  [
    [1, 1],
    ['One', 'One', 'Three', 'Four'],
  ],
  [
    [1, 2, false],
    ['One', 'One', 'One', 'Four'],
  ],
  [
    [1, 1, true],
    ['One', 'One', 'Two', 'Three', 'Four'],
  ],
  [
    [1, 0],
    ['One', 'Two', 'Three', 'Four'],
  ],
];
function build(lib, duplicate) {
  const book = new lib.Workbook();
  const sheet = book.addWorksheet('Defaults');
  for (const value of ['One', 'Two', 'Three', 'Four']) sheet.addRow([value]);
  sheet.getRow(1).height = 42;
  sheet.getCell('A1').font = { bold: true, name: 'Source' };
  duplicate(sheet);
  return book;
}

function snapshot(sheet) {
  return Array.from({ length: sheet.rowCount }, (_, i) => {
    const row = sheet.getRow(i + 1);
    return [row.getCell(1).value, row.height, row.getCell(1).font?.bold, row.getCell(1).font?.name];
  });
}

for (const [args, values] of cases) {
  for (const Writer of libraries) {
    const book = build(Writer, (sheet) => sheet.duplicateRow(...args));
    // ExcelJS creates one copy when count is omitted, but skips its style loop.
    const styled = args[1] ?? (Writer === ExcelJS ? 0 : 1);
    const expected = values.map((value, i) =>
      i <= styled ? [value, 42, true, 'Source'] : [value, undefined, undefined, undefined],
    );
    assert.deepEqual(snapshot(book.getWorksheet()), expected);
    const bytes = await book.xlsx.writeBuffer();
    for (const Reader of libraries) {
      const copy = await new Reader.Workbook().xlsx.load(bytes);
      assert.deepEqual(snapshot(copy.getWorksheet('Defaults')), expected);
    }
  }
}
console.log(
  `Checked ${cases.length} duplicateRow calls and ${cases.length * libraries.length ** 2} XLSX transfers`,
);
