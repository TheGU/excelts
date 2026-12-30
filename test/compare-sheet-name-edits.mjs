#!/usr/bin/env node
// Compare document worksheet name edits with ExcelJS 4.4.0.
// Usage: node test/compare-sheet-name-edits.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { Readable } from 'node:stream';
import { resolve } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!referenceOnly) libraries.push(await import('@thegu/excelts'));

function addAndReset(Writer) {
  const book = new Writer.Workbook();
  const first = book.addWorksheet('Custom');
  first.name = undefined;
  assert.equal(first.name, 'sheet1');
  assert.equal(book.getWorksheet('sheet1'), first);
  const collisionBook = new Writer.Workbook();
  const custom = collisionBook.addWorksheet('Custom');
  const second = collisionBook.addWorksheet('Sheet1');
  assert.throws(() => {
    custom.name = undefined;
  });
  assert.equal(custom.name, 'Custom');
  assert.equal(collisionBook.getWorksheet('Custom'), custom);
  assert.equal(collisionBook.getWorksheet('Sheet1'), second);
  return book;
}

function reusedId(Writer) {
  const book = new Writer.Workbook();
  const first = book.addWorksheet('First');
  const removed = book.addWorksheet('Removed');
  const third = book.addWorksheet('Third');
  book.removeWorksheet(removed.id);
  const replacement = book.addWorksheet('Replacement');
  assert.equal(replacement.id, removed.id);
  first.name = undefined;
  third.name = undefined;
  replacement.name = undefined;
  assert.deepEqual(
    book.worksheets.map((sheet) => sheet.name),
    ['sheet1', 'sheet3', 'sheet2'],
  );
  assert.equal(book.getWorksheet('sheet2'), replacement);
  assert.equal(book.getWorksheet('sheet3'), third);
  return book;
}

function caseOnly(Writer) {
  const book = new Writer.Workbook();
  const sheet = book.addWorksheet('Data');
  sheet.name = 'Data';
  assert.equal(sheet.name, 'Data');
  assert.throws(() => {
    sheet.name = 'data';
  });
  assert.equal(sheet.name, 'Data');
  assert.equal(book.getWorksheet('Data'), sheet);
  assert.equal(book.getWorksheet('data'), undefined);
  return book;
}

async function transfer(Writer, Reader, Next) {
  const book = new Writer.Workbook();
  const a = book.addWorksheet('Alpha');
  const b = book.addWorksheet('Beta');
  a.getCell('A1').value = 11;
  b.getCell('A1').value = 22;
  a.name = 'Renamed';
  b.name = undefined;
  const copy = await new Reader.Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(copy.getWorksheet('Renamed').getCell('A1').value, 11);
  assert.equal(copy.getWorksheet('sheet2').getCell('A1').value, 22);
  assert.equal(copy.getWorksheet(a.id), copy.getWorksheet('Renamed'));
  assert.equal(copy.getWorksheet('Alpha'), undefined);
  const loadedRenamed = copy.getWorksheet('Renamed');
  loadedRenamed.name = undefined;
  assert.equal(loadedRenamed.name, 'sheet1');
  const again = await new Next.Workbook().xlsx.load(await copy.xlsx.writeBuffer());
  assert.equal(again.getWorksheet('sheet1').getCell('A1').value, 11);
  assert.equal(again.getWorksheet('sheet2').getCell('A1').value, 22);
}

// ExcelJS streaming sheets allow case changes, but resetting the name
// leaves the required sheet name missing from workbook.xml.
async function checkStream(Writer) {
  const writer = new Writer.stream.xlsx.WorkbookWriter();
  const sheet = writer.addWorksheet('Custom');
  sheet.addRow([42]).commit();
  sheet.name = 'CUSTOM';
  assert.equal(sheet.name, 'CUSTOM');
  sheet.name = undefined;
  await writer.commit();
  const bytes = writer.stream.read();
  const xml = strFromU8(unzipSync(new Uint8Array(bytes))['xl/workbook.xml']);
  const tag = xml.match(/<sheet [^>]+>/)?.[0];
  assert.ok(tag);
  if (Writer === ExcelJS) assert.doesNotMatch(tag, /\bname=/);
  else {
    assert.match(tag, /\bname="sheet1"/);
    for (const Reader of libraries) {
      const copy = await new Reader.Workbook().xlsx.load(bytes);
      assert.equal(copy.getWorksheet('sheet1').getCell('A1').value, 42);
    }
  }
}

async function checkCsv(Lib) {
  const book = new Lib.Workbook();
  book.addWorksheet('First');
  for (const sheetName of [null, '', false, 0]) {
    await assert.rejects(book.csv.read(Readable.from(['42']), { sheetName }));
    assert.equal(book.worksheets.length, 1);
  }
  const tab = await book.csv.read(Readable.from(['42']), { sheetName: undefined });
  assert.equal(tab.name, 'sheet2');
  assert.equal(tab.getCell('A1').value, 42);
}

for (const Writer of libraries) {
  await checkCsv(Writer);
  await checkStream(Writer);
  addAndReset(Writer);
  reusedId(Writer);
  caseOnly(Writer);
  for (const Reader of libraries)
    for (const Next of libraries) await transfer(Writer, Reader, Next);
}
console.log(
  `Verified reset, ID-based defaults, lookup, collision and case-only edits across ${libraries.length} writers, ${libraries.length ** 2} reader pairs and ${libraries.length ** 3} second saves`,
);
