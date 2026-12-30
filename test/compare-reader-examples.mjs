import assert from 'node:assert/strict';
import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import { createRequire } from 'node:module';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { Readable } from 'node:stream';
import * as ExcelTS from '@thegu/excelts';
import { metadataFirst } from './reader-fixture.mjs';
if (!process.argv[2]) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(process.argv[2], 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const options = { sharedStrings: 'emit', hyperlinks: 'emit', worksheets: 'emit' };
const strings = [
  { index: 0, text: 'Entry 梅' },
  { index: 1, text: 'Link' },
  { index: 2, text: 'Total' },
];
const indexed = [
  ['Rows', 1, { sharedString: 0 }],
  ['Rows', 3, { sharedString: 0 }],
  ['Other', 1, { sharedString: 2 }],
];
const cached = [
  ['Rows', 1, 'Entry 梅'],
  ['Rows', 3, 'Entry 梅'],
  ['Other', 1, 'Total'],
];
function rowValue(sheet, row) {
  assert.equal(Array.isArray(row), false);
  return [sheet.name, row.number, row.getCell(1).value];
}
async function examples(lib, input) {
  const Reader = lib.stream.xlsx.WorkbookReader;
  const reader = new Reader(input());
  const rows = [];
  for await (const sheet of reader) {
    for await (const row of sheet) {
      rows.push(rowValue(sheet, row));
      if (sheet.name === 'Rows' && row.number === 1) assert.equal(row.getCell(2).numFmt, undefined);
    }
  }
  assert.deepEqual(rows, cached);
  const parsedRows = [],
    direct = [],
    eventStrings = [],
    hyperlinks = [];
  for await (const item of new Reader(input(), options).parse()) {
    if ('index' in item) direct.push(item);
    const { eventType, value } = item;
    if (eventType === 'shared-strings') eventStrings.push(value);
    else if (eventType === 'worksheet') {
      for await (const row of value) parsedRows.push(rowValue(value, row));
    } else if (eventType === 'hyperlinks') hyperlinks.push(value.id);
  }
  assert.deepEqual(parsedRows, indexed);
  assert.deepEqual(direct, strings);
  assert.deepEqual(hyperlinks, ['1']);
  const events = new Reader(input(), options);
  // Match the README, which starts reading immediately before adding listeners.
  const completion = events.read();
  const eventRows = [],
    callbacks = [],
    targets = [],
    refs = [],
    terminal = [];
  events.on('worksheet', (sheet) => {
    sheet.on('row', (row) => eventRows.push(rowValue(sheet, row)));
    sheet.on('hyperlink', (link) => refs.push(link.ref));
  });
  events.on('shared-strings', (item) => callbacks.push(item));
  events.on('hyperlinks', (links) => targets.push(links.id));
  events.on('end', () => terminal.push('end'));
  events.on('finished', () => terminal.push('finished'));
  events.on('error', (error) => {
    throw error;
  });
  await completion;
  assert.deepEqual(eventRows, indexed);
  assert.deepEqual(targets, hyperlinks);
  assert.deepEqual(refs, ['C1']);
  assert.deepEqual(terminal, ['end', 'finished']);
  // 4.4.0 skips shared strings when destructuring the raw parser records.
  assert.deepEqual(eventStrings, lib === ExcelJS ? [] : strings);
  assert.deepEqual(callbacks, lib === ExcelJS ? [] : strings);
}
const dir = await mkdtemp(join(tmpdir(), 'excelts-reader-'));
try {
  const path = join(dir, 'file.xlsx');
  for (const writer of [ExcelJS, ExcelTS]) {
    const book = new writer.Workbook();
    const sheet = book.addWorksheet('Rows');
    sheet.addRow(['Entry 梅', 1, { text: 'Link', hyperlink: 'https://example.org/' }]);
    sheet.getCell('B1').numFmt = '0.00';
    sheet.getCell('A3').value = 'Entry 梅';
    book.addWorksheet('Other').addRow(['Total']);
    const bytes = await book.xlsx.writeBuffer();
    const ordered = metadataFirst(bytes);
    for (const lib of [ExcelJS, ExcelTS]) {
      for (const input of lib === ExcelJS ? [ordered] : [bytes, ordered]) {
        await writeFile(path, input);
        await examples(lib, () => path);
        await examples(lib, () => Readable.from([input.subarray(0, 127), input.subarray(127)]));
      }
    }
  }
} finally {
  await rm(dir, { recursive: true, force: true });
}
console.log(
  'Checked three reader examples over 36 file and stream transfers, including shared string callback differences',
);
