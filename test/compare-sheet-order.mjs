// Compare document worksheet order, ID reuse and independent model sheet order.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

function state(book) {
  return {
    tabs: book.worksheets.map((sheet) => [sheet.id, sheet.name, sheet.orderNo]),
    values: Object.fromEntries(
      book.worksheets.map((sheet) => [sheet.name, sheet.getCell('A1').value]),
    ),
    defaultLookup: book.getWorksheet()?.id,
    lookup: book.getWorksheet('C')?.id,
    named: book.definedNames.getRanges('ForC'),
    areas: Object.fromEntries(
      book.worksheets.map((sheet) => [sheet.name, sheet.pageSetup.printArea]),
    ),
  };
}

function seed(Writer) {
  const book = new Writer.Workbook();
  const a = book.addWorksheet('A');
  const b = book.addWorksheet('B');
  const c = book.addWorksheet('C');
  assert.deepEqual([a.orderNo, b.orderNo, c.orderNo], [1, 2, 3]);
  assert.equal(book.getWorksheet()?.id, a.id, 'no-argument lookup selects the lowest ID');
  a.getCell('A1').value = 'alpha';
  b.getCell('A1').value = 'bravo';
  c.getCell('A1').value = 'charlie';
  a.pageSetup.printArea = 'A1:A2';
  b.pageSetup.printArea = 'B1:B2';
  c.pageSetup.printArea = 'C1:C2';
  book.definedNames.add('C!$A$1', 'ForC');
  // Removing the middle sheet lets D reuse ID 2, which is lower than C's ID 3.
  book.removeWorksheet(b.id);
  const d = book.addWorksheet('D');
  assert.equal(d.id, b.id);
  assert.equal(d.orderNo, 4, 'a reused ID gets an order after the remaining tabs');
  d.getCell('A1').value = 'delta';
  d.pageSetup.printArea = 'D1:D2';
  // The reused lower ID ties C; equal order numbers sort by ascending ID.
  c.orderNo = 0;
  d.orderNo = 0;
  a.orderNo = 2;
  return book;
}

const expectedTabs = [
  [2, 'D', 0],
  [3, 'C', 0],
  [1, 'A', 2],
];
function expected() {
  return {
    tabs: expectedTabs,
    values: { D: 'delta', C: 'charlie', A: 'alpha' },
    defaultLookup: 1,
    lookup: 3,
    named: { name: 'ForC', ranges: ['C!$A$1'] },
    areas: { D: 'D1:D2', C: 'C1:C2', A: 'A1:A2' },
  };
}

// Known difference: ExcelTS quotes the sheet name C, which Excel reads as a column.
function difference(value, library) {
  if (library === ExcelTS) value.named.ranges = ["'C'!$A$1"];
  return value;
}

async function roundTrip(Writer, Reader) {
  const book = seed(Writer);
  assert.deepEqual(state(book), difference(expected(), Writer));
  const bytes = await book.xlsx.writeBuffer();
  const copy = await new Reader.Workbook().xlsx.load(bytes);
  const loaded = expected();
  // XLSX tab positions are zero based and compacted on import.
  loaded.tabs = [
    [2, 'D', 0],
    [3, 'C', 1],
    [1, 'A', 2],
  ];
  assert.deepEqual(state(copy), difference(loaded, Reader));
}

for (const Writer of libraries) {
  for (const Reader of libraries) await roundTrip(Writer, Reader);
  const authored = seed(Writer);
  const model = structuredClone(authored.model);
  const byName = new Map(model.worksheets.map((sheet) => [sheet.name, sheet]));
  // Give the two model arrays different orders while retaining the same IDs.
  model.worksheets = ['D', 'A', 'C'].map((name) => byName.get(name));
  model.sheets = ['C', 'D', 'A'].map((name) => byName.get(name));
  const restored = new Writer.Workbook();
  restored.model = model;
  assert.deepEqual(
    restored.worksheets.map((sheet) => sheet.name),
    ['C', 'D', 'A'],
  );
  assert.equal(restored.getWorksheet()?.id, 1);
  assert.equal(restored.getWorksheet('C').getCell('A1').value, 'charlie');
  assert.deepEqual(restored.definedNames.getRanges('ForC'), difference(expected(), Writer).named);
  assert.equal(restored.getWorksheet('A').pageSetup.printArea, 'A1:A2');
}
console.log(
  `Verified document tab order, model array independence and metadata across ${libraries.length ** 2} writer-reader pairs`,
);
