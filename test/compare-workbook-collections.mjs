// Classify worksheet collection writes that compile against the ExcelJS declarations.
// Usage: node test/compare-workbook-collections.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { Readable } from 'node:stream';
import { metadataFirst } from './reader-fixture.mjs';

const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!process.argv.includes('--reference')) libraries.push(await import('excelts'));

function assign(owner, library) {
  const other = new library.Workbook();
  const list = [other.addWorksheet('Other')];
  if (library === ExcelJS) {
    assert.equal(owner.worksheets, undefined);
    owner.worksheets = list;
    assert.equal(owner.worksheets, list);
  } else
    assert.throws(() => {
      owner.worksheets = list;
    }, TypeError);
  return list;
}
for (const Writer of libraries) {
  const doc = new Writer.Workbook();
  const kept = doc.addWorksheet('Original');
  assert.throws(() => {
    doc.worksheets = [];
  }, TypeError);
  assert.deepEqual(doc.worksheets, [kept]);

  const writer = new Writer.stream.xlsx.WorkbookWriter();
  writer.addWorksheet('Saved').addRow(['kept']).commit();
  const list = assign(writer, Writer);
  await writer.commit();
  if (Writer === ExcelJS) assert.equal(writer.worksheets, list);
  const bytes = metadataFirst(writer.stream.read());
  for (const Reader of libraries) {
    const loaded = await new Reader.Workbook().xlsx.load(bytes);
    assert.deepEqual(
      loaded.worksheets.map((sheet) => sheet.name),
      ['Saved'],
    );
    const reader = new Reader.stream.xlsx.WorkbookReader(Readable.from([bytes]));
    const before = assign(reader, Reader);
    const values = [];
    for await (const sheet of reader)
      for await (const row of sheet) values.push([sheet.name, row.getCell(1).value]);
    assert.deepEqual(values, [['Saved', 'kept']]);
    if (Reader === ExcelJS) assert.equal(reader.worksheets, before);
  }
}
console.log(
  `Verified document and streaming worksheet collection writes (transfers checked: ${libraries.length ** 2})`,
);
