#!/usr/bin/env node
// Compare empty rich text cells, live edits and XLSX transfers.
// Usage: node test/compare-empty-rich-text.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const refPath = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!refPath) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(refPath, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

const values = {
  A1: { richText: [] },
  B1: { richText: [{ text: '' }] },
};
const name = (library) => (library === ExcelJS ? 'ExcelJS' : 'ExcelTS');
const afterRead = { A1: '', B1: values.B1, C1: '' };
const beforeRead = { ...values, C1: values.A1 };
function populate(book) {
  const sheet = book.addWorksheet('Rich');
  for (const [address, value] of Object.entries(values))
    sheet.getCell(address).value = structuredClone(value);
  const cell = sheet.getCell('C1');
  cell.value = { richText: [{ text: 'clear me' }] };
  cell.value.richText.length = 0;
}

function check(book, label, expected = afterRead) {
  const sheet = book.getWorksheet('Rich');
  for (const [address, value] of Object.entries(expected)) {
    const cell = sheet.getCell(address);
    assert.deepEqual(cell.value, value, `${label} ${address}`);
    assert.equal(
      cell.type,
      typeof value === 'string' ? ExcelJS.ValueType.String : ExcelJS.ValueType.RichText,
    );
    assert.equal(cell.text, '', `${label} ${address} text`);
  }
}

let transfers = 0;
async function modelTransfers(source, label, expected = beforeRead) {
  check(source, label, expected);
  if (referenceOnly) return;
  for (const kind of ['worksheet', 'workbook']) {
    const copy = new ExcelTS.Workbook();
    if (kind === 'worksheet')
      copy.addWorksheet('Rich').model = structuredClone(source.getWorksheet('Rich').model);
    else copy.model = structuredClone(source.model);
    check(copy, label + ' ' + kind, expected);
    const bytes = await copy.xlsx.writeBuffer();
    for (const Reader of libraries)
      check(
        await new Reader.Workbook().xlsx.load(bytes),
        label + ' ' + kind + ' -> ' + name(Reader),
      );
    transfers++;
  }
}

let pairings = 0,
  secondReads = 0;
async function roundTrip(bytes, label, inspect) {
  for (const Reader of libraries) {
    const loaded = await new Reader.Workbook().xlsx.load(bytes);
    const context = label + ' -> ' + name(Reader);
    await inspect(loaded, context, true);
    pairings++;
    const second = await loaded.xlsx.writeBuffer();
    for (const Final of libraries) {
      await inspect(
        await new Final.Workbook().xlsx.load(second),
        context + ' -> ' + name(Final),
        false,
      );
      secondReads++;
    }
  }
}

for (const Writer of libraries) {
  const source = new Writer.Workbook();
  populate(source);
  await modelTransfers(source, name(Writer) + ' fresh');
  const bytes = await source.xlsx.writeBuffer();
  await modelTransfers(source, name(Writer) + ' written');
  const sharedXml = strFromU8(unzipSync(bytes)['xl/sharedStrings.xml']);
  assert.match(sharedXml, /count="3" uniqueCount="2"/);
  await roundTrip(bytes, name(Writer), async (book, label, first) => {
    if (first) await modelTransfers(book, label + ' loaded', afterRead);
    else check(book, label);
  });
}

// Keep each streaming rich value in its own workbook: ExcelJS shared streaming
// strings can collapse distinct rich labels into one shared entry.
for (const Writer of libraries) {
  for (const [address, value] of Object.entries(values)) {
    for (const useSharedStrings of [false, true]) {
      const book = new Writer.stream.xlsx.WorkbookWriter({ useSharedStrings });
      const sheet = book.addWorksheet('Rich');
      sheet.getCell(address).value = structuredClone(value);
      sheet.commit();
      await book.commit();
      const bytes = book.stream.read();
      const expected = address === 'A1' ? (useSharedStrings ? '' : null) : value;
      const mode = useSharedStrings ? 'shared' : 'inline';
      await roundTrip(bytes, name(Writer) + ' stream ' + mode, (copy, label) => {
        assert.deepEqual(
          copy.getWorksheet('Rich').getCell(address).value,
          expected,
          label + ' ' + address,
        );
      });
    }
  }
}
console.log(
  `Verified zero-run rich text across ${pairings} document and streaming transfers, ${transfers} model assignments and ${secondReads} second reads.`,
);
