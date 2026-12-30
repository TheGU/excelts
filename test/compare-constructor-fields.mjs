#!/usr/bin/env node
// Compare public constructor fields and anchor conversions with ExcelJS 4.4.0.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';
import { png } from './image-examples.mjs';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!referenceOnly) libraries.push(await import('@thegu/excelts'));

const templateBook = new ExcelJS.Workbook();
const relTypes = templateBook.xlsx.constructor.RelType;
assert.ok(relTypes, 'ExcelJS XLSX constructor exposes RelType');
assert.equal(Object.keys(relTypes).length, 13, 'ExcelJS exposes all 13 relationship types');
const expectedRelTypes = Object.fromEntries(Object.entries(relTypes));
function verifyFields(lib, book) {
  const cell = book.getWorksheet('Pictures').getCell('A1');
  assert.equal(cell.constructor.Types, lib.ValueType);
  // Numeric TypeScript enums also contain the reverse mappings.
  for (const [name, value] of Object.entries(ExcelJS.ValueType))
    assert.equal(cell.constructor.Types[name], value);
  assert.deepEqual(book.xlsx.constructor.RelType, expectedRelTypes);
  const placement = cell.worksheet.getImages()[0].range.tl;
  const Anchor = placement.constructor;
  assert.equal(Anchor.asInstance(placement), placement);
  assert.equal(Anchor.asInstance(null), null);
  assert.equal(Anchor.asInstance(undefined), undefined);
  const plain = { col: 1.5, row: 2.25 };
  const standalone = Anchor.asInstance(plain);
  if (lib === ExcelJS) {
    assert.deepEqual(standalone.model, {
      nativeCol: 0,
      nativeRow: 0,
      nativeColOff: 0,
      nativeRowOff: 0,
    });
    assert.equal(standalone.worksheet, plain);
  } else {
    assert.deepEqual(standalone.model, {
      nativeCol: 1,
      nativeRow: 2,
      // Known difference: offsets are EMU. A default cell is 64 pixels by 15 points.
      nativeColOff: 304800,
      nativeRowOff: 47625,
    });
    assert.equal(standalone.worksheet, undefined);
  }
}

let transfers = 0;
for (const Writer of libraries) {
  const book = new Writer.Workbook();
  const sheet = book.addWorksheet('Pictures');
  sheet.getCell('A1').value = { text: 'Visit', hyperlink: 'https://example.com/exact-link' };
  const image = book.addImage({ buffer: png, extension: 'png' });
  sheet.addImage(image, { tl: { col: 1.5, row: 2.25 }, ext: { width: 20, height: 20 } });
  verifyFields(Writer, book);
  const bytes = await book.xlsx.writeBuffer();
  const xml = strFromU8(unzipSync(bytes)['xl/worksheets/_rels/sheet1.xml.rels']);
  assert.ok(xml.includes('Type="' + expectedRelTypes.Hyperlink + '"'));
  assert.ok(xml.includes('Target="https://example.com/exact-link"'));
  for (const Reader of libraries) {
    const reader = new Reader.Workbook();
    await reader.xlsx.load(bytes);
    verifyFields(Reader, reader);
    assert.equal(
      reader.getWorksheet('Pictures').getCell('A1').hyperlink,
      'https://example.com/exact-link',
    );
    transfers++;
  }
}
console.log(
  'Verified constructor fields, 13 relationship types and anchor conversion across ' +
    transfers +
    ' transfers',
);
