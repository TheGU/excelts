// Compare streaming writer model replacement with document workbook snapshots.
// Usage: node test/compare-writer-model.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { Readable } from 'node:stream';
import { metadataFirst } from './reader-fixture.mjs';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(prefix, 'package.json'));
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');
const ExcelJS = requireRef('exceljs');
const libraries = referenceOnly ? [ExcelJS] : [ExcelJS, (await import('@thegu/excelts')).default];

const stages = ['before-sheet', 'pending-row', 'after-row', 'after-sheet'];

async function exportAt(Writer, stage) {
  const writer = new Writer.stream.xlsx.WorkbookWriter();
  let sheet;
  let row;
  if (stage !== 'before-sheet') {
    sheet = writer.addWorksheet('Original');
    row = sheet.addRow(['Old']);
    if (stage === 'after-row' || stage === 'after-sheet') row.commit();
    if (stage === 'after-sheet') sheet.commit();
  }

  const document = new Writer.Workbook();
  document.addWorksheet('Replacement').addRow(['New']);
  const model = document.model;
  writer.model = model;
  if (Writer === ExcelJS) assert.equal(writer.model, model);
  else assert.notEqual(writer.model, model, 'ExcelTS stores a detached model snapshot');

  if (stage === 'before-sheet') {
    sheet = writer.addWorksheet('Original');
    row = sheet.addRow(['Old']);
  }
  assert.equal(writer.getWorksheet('Original'), sheet);
  assert.equal(writer.getWorksheet('Replacement'), undefined);
  assert.equal(writer.getWorksheet(sheet.id), sheet);
  assert.equal(writer.model.worksheets[0].name, 'Replacement');
  if (stage === 'pending-row') row.commit();
  if (stage !== 'after-sheet') sheet.commit();
  await writer.commit();
  return { bytes: writer.stream.read(), id: sheet.id };
}

let checks = 0;
for (const Writer of libraries) {
  for (const stage of stages) {
    const { bytes, id } = await exportAt(Writer, stage);
    for (const Reader of libraries) {
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      assert.deepEqual(
        loaded.worksheets.map((sheet) => sheet.name),
        ['Original'],
      );
      assert.equal(loaded.getWorksheet('Original').id, id);
      assert.equal(loaded.getWorksheet('Original').getCell('A1').value, 'Old');

      const input = Reader === ExcelJS ? metadataFirst(bytes) : bytes;
      const reader = new Reader.stream.xlsx.WorkbookReader(Readable.from([input]));
      const rows = [];
      for await (const sheet of reader)
        for await (const row of sheet) rows.push([sheet.name, row.getCell(1).value]);
      assert.deepEqual(rows, [['Original', 'Old']]);
      checks++;
    }
  }
}
console.log(`Verified streaming writer model replacement across ${checks} reader transfers`);
