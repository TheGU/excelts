// Compare assigned workbook model inputs while streaming reader metadata arrives.
// Usage: node test/compare-reader-model-inputs.mjs /tmp/excelts-reference [--reference]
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
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const libraries = ExcelTS
  ? [
      ['ExcelJS', ExcelJS],
      ['ExcelTS', ExcelTS],
    ]
  : [['ExcelJS', ExcelJS]];

async function uploadedBytes(Writer, streaming) {
  const book = streaming
    ? new Writer.stream.xlsx.WorkbookWriter({ useStyles: true })
    : new Writer.Workbook();
  book.addWorksheet('Uploaded').getCell('B2').value = 7;
  if (!streaming) return book.xlsx.writeBuffer();
  await book.commit();
  return book.stream.read();
}

function checkAssigned(model, label) {
  assert.equal(model.worksheets[0].name, 'Manual', label);
  const cell = model.worksheets[0].rows[0].cells[0];
  assert.deepEqual([cell.address, cell.value], ['B2', 12], label);
}

async function inspect(Reader, Source, bytes, ignore, label) {
  const manual = new Source.Workbook();
  manual.addWorksheet('Manual').getCell('B2').value = 12;
  const manualModel = structuredClone(manual.model);
  const reader = new Reader.stream.xlsx.WorkbookReader(Readable.from([metadataFirst(bytes)]), {
    entries: 'emit',
    worksheets: ignore ? 'ignore' : 'emit',
    sharedStrings: 'cache',
    styles: 'cache',
  });
  reader.model = manualModel;
  checkAssigned(reader.model, `${label}: assigned model`);
  let workbookEntries = 0;
  reader.on('entry', ({ type }) => {
    if (type === 'workbook') {
      workbookEntries++;
      checkAssigned(reader.model, `${label}: model at workbook entry`);
    }
  });
  const tabs = [];
  const values = [];
  for await (const sheet of reader) {
    tabs.push(sheet.name);
    assert.equal('worksheets' in reader.model, false, label);
    for await (const row of sheet) if (row.number === 2) values.push(row.getCell(2).value);
  }
  assert.deepEqual(values, ignore ? [] : [7], label);
  assert.equal('worksheets' in reader.model, false, label);
  assert.equal(workbookEntries, 1, `${label}: workbook entry count`);
  assert.deepEqual(tabs, ignore ? [] : ['Uploaded'], `${label}: tabs`);
  assert.deepEqual(
    reader.model.sheets.map((sheet) => sheet.name),
    ['Uploaded'],
    `${label}: metadata`,
  );
  reader.model = manualModel;
  checkAssigned(reader.model, `${label}: assignment after read`);
  reader.model = undefined;
  assert.equal(reader.model, undefined, `${label}: clear after read`);
}

let cases = 0;
for (const [writerName, Writer] of libraries) {
  for (const streaming of [false, true]) {
    const bytes = await uploadedBytes(Writer, streaming);
    for (const [readerName, Reader] of libraries) {
      for (const ignore of [false, true]) {
        const label = `${writerName}/streaming=${streaming}/${readerName}/ignore=${ignore}`;
        for (const [sourceName, Source] of libraries) {
          await inspect(Reader, Source, bytes, ignore, label + '/source=' + sourceName);
          cases++;
        }
      }
    }
  }
}
console.log(`Verified ${cases} streaming reader model input cases`);
