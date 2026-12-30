#!/usr/bin/env node
// Compare streaming workbook and worksheet reader surfaces with ExcelJS.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { Readable } from 'node:stream';
import { metadataFirst } from './reader-fixture.mjs';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!referenceOnly) libraries.push(await import('@thegu/excelts'));

async function write(Library) {
  const book = new Library.Workbook();
  const sheet = book.addWorksheet('Populated');
  sheet.getColumn(1).width = 19;
  sheet.getColumn(2).hidden = true;
  sheet.addRow(['alpha', 27]);
  sheet.addRow(['beta', 39]);
  return book.xlsx.writeBuffer();
}

async function probe(Library, bytes) {
  const source = Readable.from([bytes]);
  const reader = new Library.stream.xlsx.WorkbookReader(source, { worksheets: 'emit' });

  const inherited = [
    'addWorksheet',
    'removeWorksheetEx',
    'removeWorksheet',
    'getWorksheet',
    'eachSheet',
    'clearThemes',
    'addImage',
    'getImage',
  ];
  function checkMethods() {
    for (const name of inherited)
      assert.equal(typeof reader[name], Library === ExcelJS ? 'undefined' : 'function', name);
  }
  checkMethods();
  assert.equal(reader.stream, undefined);
  const sheets = [];
  const values = [];
  for await (const parsed of reader) {
    sheets.push(parsed);
    for await (const row of parsed)
      values.push([row.number, row.getCell(1).value, row.getCell(2).value]);
  }
  assert.equal(reader.stream, source);
  assert.deepEqual(values, [
    [1, 'alpha', 27],
    [2, 'beta', 39],
  ]);
  assert.deepEqual(
    sheets.map((item) => item.name),
    ['Populated'],
  );
  checkMethods();

  const sheetReader = sheets[0];
  assert.equal(typeof sheetReader.getColumn, 'function');
  assert.ok(Array.isArray(sheetReader.columns));
  const expected =
    Library === ExcelJS
      ? [
          [1, undefined, false],
          [2, undefined, false],
        ]
      : [
          [1, 19, false],
          [2, 9, true],
        ];
  const describe = ({ number, width, hidden }) => [number, width, hidden];
  assert.deepEqual(sheetReader.columns.map(describe), expected);
  assert.deepEqual(
    [1, 2].map((index) => describe(sheetReader.getColumn(index))),
    expected,
  );
  const { top, left, bottom, right } = sheetReader.dimensions;
  assert.deepEqual({ top, left, bottom, right }, { top: 1, left: 1, bottom: 2, right: 2 });

  if (Library !== ExcelJS) {
    assert.equal(reader.getImage(1), undefined);
    assert.equal(reader.getWorksheet('Populated'), undefined);
    const added = reader.addWorksheet('Added');
    assert.equal(reader.getWorksheet('Added'), added);
    assert.equal(reader.worksheets.length, 1);
  }
}

for (const Writer of libraries) {
  const bytes = await write(Writer);
  const ordered = metadataFirst(bytes);
  for (const Reader of libraries) {
    await probe(Reader, ordered);
    if (Reader !== ExcelJS) await probe(Reader, bytes);
  }
}
console.log(
  `Verified streaming reader methods and worksheet properties in ${libraries.length * (2 * libraries.length - 1)} transfers`,
);
