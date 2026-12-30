#!/usr/bin/env node
// Compare direct worksheet shared string resolution against ExcelJS 4.4.0.
// Usage: node test/compare-worksheet-strings.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { Readable } from 'node:stream';
import { strFromU8, unzipSync } from 'fflate';
import { metadataFirst, realWorksheetReader } from './reader-fixture.mjs';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!referenceOnly) libraries.push(await import('@thegu/excelts'));

const strings = ['one', { richText: [{ text: 'Bold', font: { bold: true } }, { text: ' plain' }] }];
const source = new ExcelJS.Workbook();
source.addWorksheet('Strings').addRows([['one'], [strings[1]], ['one']]);
const archive = await source.xlsx.writeBuffer({ useSharedStrings: true });
const files = unzipSync(archive);
const table = strFromU8(files['xl/sharedStrings.xml']);
assert.match(table, /<t>one<\/t>/);
assert.match(table, /<r><rPr><b\/><\/rPr><t>Bold<\/t><\/r>/);
const worksheetXml = strFromU8(files['xl/worksheets/sheet1.xml']);
const indexes = [...worksheetXml.matchAll(/t="s"><v>(\d+)<\/v>/g)].map((match) => Number(match[1]));
assert.deepEqual(indexes, [0, 1, 0], 'fixture must reference both entries and repeat index zero');
const sharedModes = [undefined, 'ignore', 'cache', 'emit'];

function snapshot(value) {
  return value?.richText ? value.richText.map((run) => [run.text, run.font?.bold ?? false]) : value;
}

async function observe(WorksheetReader, owner, key, mode, api) {
  const options = { worksheets: 'emit', ...(mode === undefined ? {} : { sharedStrings: mode }) };
  const sheet = new WorksheetReader({
    workbook: owner,
    id: 1,
    [key]: Readable.from([worksheetXml]),
    options,
  });
  const events = [];
  const record = (row) => events.push([row.number, snapshot(row.getCell(1).value)]);
  if (api === 'iterate') for await (const row of sheet) record(row);
  else {
    sheet.on('row', record);
    sheet.on('finished', () => events.push('finished'));
    await sheet.read();
  }
  return events;
}

let count = 0;
for (const Reader of libraries) {
  const WorksheetReader = await realWorksheetReader(Reader);
  const cached = new Reader.stream.xlsx.WorkbookReader(Readable.from([metadataFirst(archive)]), {
    worksheets: 'emit',
    sharedStrings: 'cache',
  });
  for await (const sheet of cached) for await (const row of sheet) void row;
  assert.deepEqual(cached.sharedStrings.map(snapshot), strings.map(snapshot));
  for (const owner of [new Reader.Workbook(), cached]) {
    for (const key of Reader === ExcelJS ? ['iterator'] : ['iterator', 'entry']) {
      for (const mode of sharedModes)
        for (const api of ['iterate', 'events']) {
          const label = [
            Reader === ExcelJS ? 'ExcelJS' : 'ExcelTS',
            owner === cached ? 'cached' : 'plain',
            key,
            mode ?? 'omitted',
            api,
          ].join('/');
          const actual = await observe(WorksheetReader, owner, key, mode, api);
          const expected = indexes.map((id, i) => [
            i + 1,
            owner === cached ? snapshot(strings[id]) : { sharedString: id },
          ]);
          if (api === 'events') expected.push('finished');
          assert.deepEqual(actual, expected, label);
          count++;
        }
    }
  }
}
console.log(
  `Verified ${count} direct worksheet string reads with shared indexes ${indexes.join(',')}`,
);
