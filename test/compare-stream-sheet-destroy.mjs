#!/usr/bin/env node
// Compare streaming worksheet destruction with ExcelJS 4.4.0.
// Usage: node test/compare-stream-sheet-destroy.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { realWorksheetReader } from './reader-fixture.mjs';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!referenceOnly) libraries.push(await import('@thegu/excelts'));

async function writerCase(Source, Readers, stage) {
  const writer = new Source.stream.xlsx.WorkbookWriter();
  const original = writer.addWorksheet('Original');
  const other = writer.addWorksheet('Other');
  if (stage !== 'before-row') original.addRow(['kept']).commit();
  if (stage === 'after-sheet') original.commit();

  assert.throws(() => original.destroy(), { message: 'Invalid Operation: destroy' });
  assert.equal(writer.getWorksheet(original.id), original);
  if (stage === 'before-row') original.addRow(['kept']).commit();
  other.addRow(['other']).commit();
  if (stage !== 'after-sheet') original.commit();
  other.commit();
  await writer.commit();
  const archive = writer.stream.read();
  assert.ok(archive);
  for (const Reader of Readers) {
    const loaded = await new Reader.Workbook().xlsx.load(archive);
    assert.deepEqual(
      loaded.worksheets.map((sheet) => sheet.name),
      ['Original', 'Other'],
    );
    assert.equal(loaded.getWorksheet('Original').getCell('A1').value, 'kept');
    assert.equal(loaded.getWorksheet('Other').getCell('A1').value, 'other');
  }
}

const xml =
  '<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1"/><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>kept</t></is></c></row></sheetData></worksheet>';
async function readerCase(Reader, WorksheetReader, afterRead) {
  const iterator = (async function* () {
    yield xml;
  })();
  const sheet = new WorksheetReader({
    workbook: new Reader.Workbook(),
    id: 1,
    iterator,
    options: { worksheets: 'emit' },
  });
  const rows = [];
  if (afterRead) for await (const row of sheet) rows.push([row.number, row.getCell(1).value]);
  assert.throws(() => sheet.destroy(), { message: 'Invalid Operation: destroy' });
  if (!afterRead) for await (const row of sheet) rows.push([row.number, row.getCell(1).value]);
  assert.deepEqual(rows, [[1, 'kept']]);
}

for (const Source of libraries) {
  for (const stage of ['before-row', 'after-row', 'after-sheet'])
    await writerCase(Source, libraries, stage);
  const WorksheetReader = await realWorksheetReader(Source);
  await readerCase(Source, WorksheetReader, false);
  await readerCase(Source, WorksheetReader, true);
}
console.log(
  `Verified ${3 * libraries.length ** 2} saved workbook transfers and ${2 * libraries.length} worksheet reader checks`,
);
