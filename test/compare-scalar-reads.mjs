// Exercise the members for which ExcelJS promises a narrower or different type.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { Readable } from 'node:stream';
import { unzipSync, zipSync } from 'fflate';
import ExcelTS from 'excelts';
import { metadata, scalarReads } from './scalar-reads.mjs';

const prefix = process.argv[2];
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const reference = createRequire(resolve(prefix, 'package.json'));
assert.equal(reference('exceljs/package.json').version, '4.4.0');
const ExcelJS = reference('exceljs');
const libraries = [ExcelJS, ExcelTS];
const read = (type, value) => Object.fromEntries(scalarReads[type].map((key) => [key, value[key]]));
const labels = Object.fromEntries(metadata.map((key) => [key, key + ' & 李']));
const missing = Object.fromEntries(metadata.map((key) => [key, undefined]));
const defaults = { ...missing, creator: 'ExcelJS', lastModifiedBy: 'ExcelJS' };
const blank = {
  hyperlink: undefined,
  name: undefined,
  formula: undefined,
  numFmt: undefined,
  col: 2,
  row: 3,
};
const empty = { dimensions: null, height: undefined, numFmt: undefined };
const link = 'https://example.org/';
function checkEdited(sheet) {
  const row = sheet.getRow(3);
  assert.deepEqual(read('Row', row), {
    dimensions: { min: 2, max: 5 },
    height: 22.5,
    numFmt: '0.00',
  });
  assert.deepEqual(read('Cell', row.getCell(2)), {
    ...blank,
    name: 'Total',
    formula: '2+2',
    numFmt: '0.000',
  });
  assert.deepEqual(read('Cell', row.getCell(5)), {
    ...blank,
    col: 5,
    hyperlink: link,
    numFmt: '0.00',
  });
}

function checkRangeAndClear(sheet) {
  const area = sheet.dimensions;
  assert.deepEqual(read('Range', area), { sheetName: undefined });
  area.sheetName = sheet.name;
  assert.deepEqual(read('Range', area), { sheetName: 'Sales' });
  assert.equal(area.range, 'Sales!B3:E3');
  assert.equal(sheet.dimensions.sheetName, undefined);
  const row = sheet.getRow(3);
  row.getCell(2).value = undefined;
  row.getCell(5).value = null;
  row.numFmt = undefined;
  row.height = undefined;
  assert.deepEqual(read('Row', row), empty);
  assert.deepEqual(read('Cell', row.getCell(2)), { ...blank, name: 'Total' });
  assert.deepEqual(read('Cell', row.getCell(5)), { ...blank, col: 5 });
}

async function checkReader(lib, bytes) {
  // Keep workbook.xml first to avoid the reference reader's entry timing issue.
  const parts = unzipSync(bytes);
  const ordered = zipSync({ 'xl/workbook.xml': parts['xl/workbook.xml'], ...parts });
  const type = 'stream.xlsx.WorkbookReader';
  const reader = new lib.stream.xlsx.WorkbookReader(Readable.from([Buffer.from(ordered)]), {});
  assert.deepEqual(read(type, reader), missing);
  const custom = Object.fromEntries(metadata.map((key) => [key, 'caller ' + key]));
  Object.assign(reader, custom);
  const rows = [];
  for await (const sheet of reader) for await (const row of sheet) rows.push(row.number);
  assert.deepEqual(rows, [3]);
  assert.deepEqual(read(type, reader), custom);
}

for (const source of libraries)
  for (const streaming of [false, true]) {
    const type = streaming ? 'stream.xlsx.WorkbookWriter' : 'Workbook';
    const book = streaming
      ? new source.stream.xlsx.WorkbookWriter({ useStyles: true })
      : new source.Workbook();
    assert.deepEqual(
      read(type, book),
      streaming
        ? defaults
        : {
            ...missing,
            category: '',
            company: '',
            description: '',
            keywords: '',
            manager: '',
            subject: '',
            title: '',
          },
    );
    Object.assign(book, labels);
    const sheet = book.addWorksheet('Sales');
    const row = sheet.getRow(3);
    const cell = row.getCell(2);
    assert.deepEqual(read('Cell', cell), blank);
    assert.deepEqual(read('Row', row), empty);
    cell.value = 0;
    assert.deepEqual(row.dimensions, { min: 2, max: 2 });
    row.height = 22.5;
    row.numFmt = '0.00';
    cell.value = { formula: '2+2', result: 4 };
    cell.name = 'Total';
    cell.numFmt = '0.000';
    row.getCell(5).value = { text: 'Link', hyperlink: link };
    checkEdited(sheet);
    const bytes = streaming
      ? (await book.commit(), book.stream.read())
      : await book.xlsx.writeBuffer();
    assert.deepEqual(read(type, book), labels);
    // The reference streaming app properties part omits the assigned labels.
    const expected =
      source === ExcelJS && streaming ? { ...labels, company: '', manager: undefined } : labels;
    for (const dest of libraries) {
      const copy = await new dest.Workbook().xlsx.load(bytes);
      assert.deepEqual(read('Workbook', copy), expected);
      checkEdited(copy.getWorksheet());
      checkRangeAndClear(copy.getWorksheet());
    }
    if (!streaming) await checkReader(source, bytes);
  }
console.log(
  'Verified 37 scalar read differences across defaults, edits, clears and eight XLSX transfers',
);
