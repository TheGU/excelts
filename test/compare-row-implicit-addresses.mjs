// Verify row model address inference and its XLSX round trips.
// Usage: node test/compare-row-implicit-addresses.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

const source = {
  cells: [
    { type: 2, value: 10, style: {}, address: 'B3' },
    { type: 2, value: 20, style: {} },
    { type: 2, value: 30, style: {} },
    { type: 2, value: 40, style: {}, address: 'G3' },
    { type: 2, value: 50, style: {} },
    { type: 2, value: 60, style: {}, address: '' },
    { type: 2, value: 70, style: {}, address: null },
  ],
  number: 3,
  min: 2,
  max: 10,
  style: {},
  hidden: false,
  outlineLevel: 0,
  collapsed: false,
};
const snapshot = structuredClone(source);
function addRow(Writer) {
  const sheet = new Writer.Workbook().addWorksheet('Implicit');
  const row = sheet.getRow(3);
  row.model = source;
  assert.deepEqual(source, snapshot, 'assignment leaves the source model untouched');
  assert.deepEqual(
    [2, 3, 4, 7, 8].map((column) => row.getCell(column).value),
    [10, 20, 30, 40, 50],
  );
  assert.equal(row.getCell(5).value, null);
  assert.equal(row.getCell(6).value, null);
  const modelCells = row.model.cells;
  const addressForValue = (value) => modelCells.find((cell) => cell.value === value)?.address;
  assert.deepEqual(
    [
      addressForValue(10),
      addressForValue(20),
      addressForValue(30),
      addressForValue(40),
      addressForValue(50),
      addressForValue(60),
      addressForValue(70),
    ],
    Writer === ExcelJS
      ? ['B3', undefined, undefined, 'G3', undefined, '', null]
      : ['B3', 'C3', 'D3', 'G3', 'H3', 'I3', 'J3'],
  );
  assert.deepEqual([row.getCell(9).value, row.getCell(10).value], [60, 70]);
  return row;
}

for (const Writer of libraries) {
  const row = addRow(Writer);
  const transferBook = new Writer.Workbook();
  const sheet = transferBook.addWorksheet('Implicit');
  // Keep null and empty address fields for in-memory probes on ExcelJS.
  // For the transfer, use omitted addresses there and check the original
  // mixed representation through the ExcelTS writer.
  const cells =
    Writer === ExcelJS
      ? source.cells.map(({ address, ...cell }) => (address ? { address, ...cell } : cell))
      : source.cells;
  sheet.getRow(3).model = { ...source, cells };
  const bytes = await transferBook.xlsx.writeBuffer();
  const xml = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
  assert.deepEqual(
    [...xml.matchAll(/<c(?: r="([^"]+)")?[ >]/g)].map((match) => match[1]),
    Writer === ExcelJS
      ? ['B3', undefined, undefined, 'G3', undefined, undefined, undefined]
      : ['B3', 'C3', 'D3', 'G3', 'H3', 'I3', 'J3'],
  );
  for (const Reader of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    const loaded = copy.getWorksheet('Implicit').getRow(3);
    assert.deepEqual(
      [2, 3, 4, 7, 8, 9, 10].map((column) => loaded.getCell(column).value),
      [10, 20, 30, 40, 50, 60, 70],
      `${Writer.name} -> ${Reader.name}`,
    );
    assert.equal(loaded.getCell(5).value, null);
    assert.equal(loaded.getCell(6).value, null);
  }
  assert.equal(row.number, 3);
}

for (const Writer of libraries) {
  const sheet = new Writer.Workbook().addWorksheet('Errors');
  const row = sheet.getRow(3);
  const base = { type: 2, value: 1, style: {} };
  assert.throws(
    () => {
      row.model = { ...source, cells: [{ ...base }, { ...base, address: 'B3' }] };
    },
    /address|inconsistent|undefined/i,
    `${Writer.name} rejects a missing first address`,
  );
  assert.throws(
    () => {
      row.model = { ...source, cells: [{ ...base, address: 'XFD3' }, base] };
    },
    /address|column|range|inconsistent/i,
    `${Writer.name} rejects continuation after XFD`,
  );
}
console.log(
  `Verified row model address inference across ${libraries.length ** 2} XLSX writer-reader pairs`,
);
