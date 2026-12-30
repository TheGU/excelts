#!/usr/bin/env node
// Compare streaming reader instance fields and direct worksheet construction.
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

async function* sheetXml() {
  yield Buffer.from(
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>42</v></c></row></sheetData></worksheet>',
  );
}

async function write(Writer) {
  const book = new Writer.Workbook();
  book.addWorksheet('First').addRow(['one']);
  book.addWorksheet('Second').addRow(['two']);
  return book.xlsx.writeBuffer();
}

async function probe(ReaderLib, bytes) {
  const source = Readable.from([bytes]);
  const reader = new ReaderLib.stream.xlsx.WorkbookReader(source, { worksheets: 'emit' });
  assert.equal(reader.stream, undefined);
  assert.equal(reader.workbookRels, undefined);
  const sheets = [];
  let expectedRels;
  for await (const sheet of reader) {
    assert.equal(reader.stream, source);
    const rels = reader.workbookRels.map(({ Id, Type, Target }) => ({ Id, Type, Target }));
    assert.ok(rels.length > 0);
    for (const rel of reader.workbookRels)
      assert.deepEqual(Object.keys(rel), ['Id', 'Type', 'Target']);
    if (expectedRels) assert.deepEqual(rels, expectedRels);
    else expectedRels = rels;
    assert.equal(typeof sheet[Symbol.asyncIterator], 'function');
    assert.equal(typeof sheet.iterator[Symbol.asyncIterator], 'function');
    let firstRow;
    for await (const row of sheet) firstRow ??= row;
    assert.equal(firstRow?.getCell(1).value, sheet.name === 'First' ? 'one' : 'two');
    sheets.push(sheet);
  }
  assert.equal(reader.stream, source);
  assert.deepEqual(
    reader.workbookRels.map(({ Id, Type, Target }) => ({ Id, Type, Target })),
    expectedRels,
  );
  assert.deepEqual(
    sheets.map(({ name }) => name),
    ['First', 'Second'],
  );

  const WorksheetReader = sheets[0].constructor;
  const iterator = sheetXml();
  const direct = new WorksheetReader({
    workbook: reader,
    id: 2,
    iterator,
    options: { worksheets: 'emit' },
  });
  assert.equal(direct.iterator, iterator);
  const values = [];
  for await (const row of direct) values.push(row.getCell(1).value);
  assert.deepEqual(values, [42]);
  return expectedRels;
}

for (const Writer of libraries) {
  const bytes = await write(Writer);
  const ordered = metadataFirst(bytes);
  const expected = await probe(ExcelJS, ordered);
  for (const Reader of libraries.slice(1)) {
    assert.deepEqual(await probe(Reader, bytes), expected);
    assert.deepEqual(await probe(Reader, ordered), expected);
  }
}
console.log(
  `Verified reader fields, ordered relationships and direct worksheet iteration across ${libraries.length * (2 * libraries.length - 1)} transfers`,
);
