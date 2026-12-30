#!/usr/bin/env node
// Compare rectangular hyperlink references in direct streaming worksheets.
// Usage: node test/compare-worksheet-link-ranges.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { Readable } from 'node:stream';
import { realWorksheetReader } from './reader-fixture.mjs';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!referenceOnly) libraries.push(await import('@thegu/excelts'));

const references = ['A1:B2', 'C3:XFD1048576'];
const worksheetXml =
  '<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><dimension ref="A1"/><sheetData><row r="1"><c r="A1"><v>42</v></c></row></sheetData><hyperlinks><hyperlink ref="A1:B2" r:id="rId1"/><hyperlink ref="C3:XFD1048576" r:id="rId2"/></hyperlinks></worksheet>';

async function observe(Reader, WorksheetReader, key, worksheetMode, hyperlinkMode, api) {
  const sheet = new WorksheetReader({
    workbook: new Reader.Workbook(),
    id: 1,
    [key]: Readable.from([worksheetXml]),
    options: { worksheets: worksheetMode, hyperlinks: hyperlinkMode },
  });
  const events = [];
  const rows = [];
  const record = (row) => rows.push([row.number, row.getCell(1).value]);
  if (api === 'iterate') {
    for await (const row of sheet) record(row);
  } else if (api === 'parse') {
    for await (const batch of sheet.parse())
      for (const event of batch)
        events.push(
          event.eventType === 'row'
            ? ['row', event.value.number, event.value.getCell(1).value]
            : ['hyperlink', event.value.ref, event.value.rId],
        );
  } else {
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
  }
  if (hyperlinkMode === 'cache') assert.deepEqual(Object.keys(sheet.hyperlinks), references);
  return {
    events,
    rows,
    links: sheet.hyperlinks
      ? Object.values(sheet.hyperlinks).map((link) => [link.ref, link.rId])
      : null,
  };
}

function expected(worksheetMode, hyperlinkMode, api) {
  const rows = worksheetMode === 'emit' ? [[1, 42]] : [];
  const links = references.map((reference, index) => [reference, `rId${index + 1}`]);
  const events = [];
  if (api !== 'iterate') {
    for (const row of rows) events.push(['row', ...row]);
    if (hyperlinkMode === 'emit') for (const link of links) events.push(['hyperlink', ...link]);
    if (api === 'read') events.push(['finished']);
  }
  return {
    events,
    rows: api === 'parse' ? [] : rows,
    links: hyperlinkMode === 'cache' ? links : null,
  };
}

let cases = 0;
for (const Reader of libraries) {
  const WorksheetReader = await realWorksheetReader(Reader);
  // ExcelJS accepts the runtime iterator spelling; ExcelTS also exposes the
  // declared entry spelling. Both modes are selected explicitly here.
  for (const key of Reader === ExcelJS ? ['iterator'] : ['iterator', 'entry'])
    for (const worksheetMode of ['emit', 'ignore'])
      for (const hyperlinkMode of ['cache', 'emit'])
        for (const api of ['iterate', 'parse', 'read']) {
          const label = `${Reader === ExcelJS ? 'ExcelJS' : 'ExcelTS'}/${key}/${worksheetMode}/${hyperlinkMode}/${api}`;
          const actual = await observe(
            Reader,
            WorksheetReader,
            key,
            worksheetMode,
            hyperlinkMode,
            api,
          );
          assert.deepEqual(actual, expected(worksheetMode, hyperlinkMode, api), label);
          cases++;
        }
}
console.log(`Verified ${cases} direct rectangular hyperlink range cases`);
