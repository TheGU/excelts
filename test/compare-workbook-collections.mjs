// Classify worksheet collection writes that compile against the ExcelJS declarations.
// Usage: node test/compare-workbook-collections.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { Readable } from 'node:stream';
import { unzipSync } from 'fflate';
import { metadataFirst } from './reader-fixture.mjs';

const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!process.argv.includes('--reference')) libraries.push(await import('@thegu/excelts'));

function otherSheet(library) {
  const workbook = new library.Workbook();
  const sheet = workbook.addWorksheet('Other');
  return sheet;
}

function assign(owner, list, source) {
  owner.worksheets = list;
  assert.equal(owner.worksheets, list);
  list[0].name = 'Changed';
  list.push(otherSheet(source));
  assert.equal(owner.worksheets, list);
  assert.equal(owner.worksheets[0].name, 'Changed');
  assert.equal(owner.worksheets.at(-1).name, 'Other');
}

for (const Writer of libraries) {
  const doc = new Writer.Workbook();
  const kept = doc.addWorksheet('Original');
  assert.throws(() => {
    doc.worksheets = [];
  }, TypeError);
  assert.deepEqual(doc.worksheets, [kept]);

  for (const Source of libraries) {
    const writer = new Writer.stream.xlsx.WorkbookWriter();
    const saved = writer.addWorksheet('Saved');
    saved.getCell('A1').value = 17;
    saved.commit();
    const list = [otherSheet(Source)];
    assign(writer, list, Source);
    assert.equal(writer.getWorksheet('Saved'), saved);
    await writer.commit();
    assert.equal(writer.worksheets, list);

    const bytes = metadataFirst(writer.stream.read());
    const parts = unzipSync(bytes);
    const workbookXml = new TextDecoder().decode(parts['xl/workbook.xml']);
    const appXml = new TextDecoder().decode(parts['docProps/app.xml']);
    assert.match(workbookXml, /name="Saved"/);
    assert.doesNotMatch(workbookXml, /name="Changed"/);
    assert.doesNotMatch(workbookXml, /name="Other"/);
    assert.match(appXml, />Saved</);
    assert.doesNotMatch(appXml, />(?:Changed|Other)</);

    for (const Reader of libraries) {
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      assert.deepEqual(
        loaded.worksheets.map((sheet) => sheet.name),
        ['Saved'],
      );
      assert.equal(loaded.getWorksheet('Saved').getCell('A1').value, 17);

      const reader = new Reader.stream.xlsx.WorkbookReader(Readable.from([bytes]));
      const before = [otherSheet(Source)];
      assign(reader, before, Source);
      const values = [];
      for await (const sheet of reader)
        for await (const row of sheet) values.push([sheet.name, row.getCell(1).value]);
      assert.deepEqual(values, [['Saved', 17]]);
      assert.equal(reader.worksheets, before);
    }
  }
}
console.log(
  `Verified document rejection and streaming worksheet collection writes (transfers checked: ${libraries.length ** 3})`,
);
