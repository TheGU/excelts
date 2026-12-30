#!/usr/bin/env node
// Compare direct streaming WorksheetReader selection and hyperlink modes.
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

const xml =
  '<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><dimension ref="A1:A4"/><sheetData><row r="1"><c r="A1"><v>42</v></c></row><row r="4"><c r="A4"><v>7</v></c></row></sheetData><hyperlinks><hyperlink ref="A1" r:id="rId9"/></hyperlinks></worksheet>';
const worksheetModes = [undefined, 'ignore', 'emit'];
const hyperlinkModes = [undefined, 'ignore', 'cache', 'emit'];
const APIs = ['parse', 'read', 'iterate'];

async function observe(Reader, WorksheetReader, worksheetMode, hyperlinkMode, api) {
  let opens = 0;
  const iterator = (async function* () {
    opens++;
    yield xml;
  })();
  const sheet = new WorksheetReader({
    workbook: new Reader.Workbook(),
    id: 1,
    iterator,
    options: {
      ...(worksheetMode === undefined ? {} : { worksheets: worksheetMode }),
      ...(hyperlinkMode === undefined ? {} : { hyperlinks: hyperlinkMode }),
    },
  });
  const events = [];
  const rows = [];
  const record = (row) => rows.push([row.number, row.getCell(1).value]);
  if (api === 'parse') {
    for await (const batch of sheet.parse())
      for (const event of batch)
        events.push(
          event.eventType === 'row'
            ? ['row', event.value.number, event.value.getCell(1).value]
            : ['hyperlink', event.value.ref, event.value.rId],
        );
  } else if (api === 'read') {
    sheet.on('row', (row) => {
      record(row);
      events.push(['row', row.number, row.getCell(1).value]);
    });
    sheet.on('hyperlink', (link) => events.push(['hyperlink', link.ref, link.rId]));
    sheet.on('finished', () => events.push(['finished']));
    sheet.on('error', (error) => {
      throw error;
    });
    await sheet.read();
  } else {
    for await (const row of sheet) record(row);
  }
  return {
    opens,
    events,
    rows,
    links: sheet.hyperlinks
      ? Object.values(sheet.hyperlinks).map((link) => [link.ref, link.rId])
      : null,
    extent: [
      sheet.dimensions.top,
      sheet.dimensions.left,
      sheet.dimensions.bottom,
      sheet.dimensions.right,
    ],
  };
}

function expected(worksheetMode, hyperlinkMode, api) {
  const emitRows = worksheetMode === 'emit';
  const emitLinks = hyperlinkMode === 'emit';
  const cache = hyperlinkMode === 'cache';
  const rows = emitRows
    ? [
        [1, 42],
        [4, 7],
      ]
    : [];
  const events = [];
  if (api !== 'iterate') {
    for (const row of rows) events.push(['row', ...row]);
    if (emitLinks) events.push(['hyperlink', 'A1', 'rId9']);
    if (api === 'read') events.push(['finished']);
  }
  return {
    opens: Number(emitRows || emitLinks || cache),
    events,
    rows: api === 'parse' ? [] : rows,
    links: cache ? [['A1', 'rId9']] : null,
    extent: [1, 1, emitRows ? 4 : 1, 1],
  };
}

for (const Reader of libraries) {
  const WorksheetReader = await realWorksheetReader(Reader);
  const label = Reader === ExcelJS ? 'ExcelJS' : 'ExcelTS';
  for (const worksheetMode of worksheetModes)
    for (const hyperlinkMode of hyperlinkModes)
      for (const api of APIs) {
        const key = `${label}/${worksheetMode ?? 'omitted'}/${hyperlinkMode ?? 'omitted'}/${api}`;
        const result = await observe(Reader, WorksheetReader, worksheetMode, hyperlinkMode, api);
        assert.deepEqual(result, expected(worksheetMode, hyperlinkMode, api), key);
      }
}
console.log(
  `Verified 36 direct worksheet selection cases per library across ${libraries.length} libraries`,
);
