// Run every accepted loose input in ExcelJS 4.4.0 and ExcelTS, then read both
// files with ExcelJS. A case with `differs` records an intentional difference:
// ExcelTS writes what the case says instead of what ExcelJS writes.
// Usage: node test/compare-loose-input.mjs /tmp/excelts-reference
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import * as ExcelTS from 'excelts';

if (!process.argv[2]) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(process.argv[2], 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');

async function run(library, { build, read }) {
  const book = new library.Workbook();
  const sheet = book.addWorksheet('S');
  await build(sheet, book);
  const bytes = await book.xlsx.writeBuffer();
  const copy = new ExcelJS.Workbook();
  await copy.xlsx.load(bytes);
  return read(copy.getWorksheet('S'), copy);
}

const cases = [];
const add = (name, build, read, differs) => cases.push({ name, build, read, differs });
const A1 = (sheet) => sheet.getCell('A1').value;
const value = (name, input, differs) =>
  add(name, (sheet) => (sheet.getCell('A1').value = input), A1, differs);

// Formulas. ExcelJS keeps the equals sign, which Excel has to repair.
value('leading equals', { formula: '=A2+1' }, { formula: 'A2+1' });
value('spaced equals', { formula: ' = A2+1', result: 2 }, { formula: 'A2+1', result: 2 });
// ExcelJS stores these records as JSON text. ExcelTS keeps the result.
value('empty formula', { formula: '' }, null);
value('null formula', { formula: null, result: 'kept' }, 'kept');
value('absent formula', { formula: undefined, result: 3 }, 3);
value('NaN result', { formula: 'A2', result: NaN });
add(
  'table formulas',
  (sheet) =>
    sheet.addTable({
      name: 'T',
      ref: 'A1',
      totalsRow: true,
      columns: [
        { name: 'a' },
        { name: 'b', totalsRowFunction: 'custom', totalsRowFormula: '=1+1' },
      ],
      rows: [[1, { formula: '=A2' }]],
    }),
  (sheet) => [sheet.getCell('B2').value, sheet.getCell('B3').value],
  [{ formula: 'A2' }, { formula: '1+1' }],
);

// Dates outside the years Excel displays.
for (const [name, time] of [
  ['1850', Date.UTC(1850, 0, 1, 12)],
  ['1899-12-29', Date.UTC(1899, 11, 29)],
  ['year 12000', Date.UTC(12000, 1, 1)],
])
  for (const date1904 of [false, true])
    add(
      `${name} 1904=${date1904}`,
      (sheet, book) => {
        book.properties.date1904 = date1904;
        sheet.getCell('A1').value = new Date(time);
      },
      A1,
    );

value('unpaired surrogate', 'a\ud800b');
value('rich surrogate', { richText: [{ text: 'a\udc00' }, { text: 'b' }] });
add(
  'note and header surrogate',
  (sheet) => {
    sheet.getCell('A1').value = 1;
    sheet.getCell('A1').note = 'n\ud800';
    sheet.headerFooter.oddHeader = 'h\udc00';
  },
  (sheet) => [sheet.getCell('A1').note, sheet.headerFooter.oddHeader],
);

const url = 'https://example.com/';
// ExcelJS stores a link without a label or a target as JSON text.
value('link without text', { hyperlink: url }, { text: url, hyperlink: url });
value('link null text', { text: null, hyperlink: url }, { text: url, hyperlink: url });
value('empty target', { text: 'a', hyperlink: '' }, 'a');
value('null target', { text: 'a', hyperlink: null }, 'a');
value('absent target', { text: 'a', hyperlink: undefined }, 'a');
value('null tooltip', { text: 'a', hyperlink: url, tooltip: null });
value('numeric run', { richText: [{ text: 5 }] });

for (const { name, build, read, differs } of cases) {
  const expected = await run(ExcelJS, { build, read });
  const actual = await run(ExcelTS, { build, read });
  if (differs === undefined) assert.deepStrictEqual(actual, expected, name);
  else {
    assert.deepStrictEqual(actual, differs, name);
    assert.notDeepStrictEqual(expected, differs, `${name} no longer differs`);
  }
}
console.log(`${cases.length} loose inputs checked`);
