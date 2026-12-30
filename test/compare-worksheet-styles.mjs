#!/usr/bin/env node
// Compare direct worksheet style resolution against ExcelJS 4.4.0.
// Usage: node test/compare-worksheet-styles.mjs /tmp/excelts-reference [--reference]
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

const source = new ExcelJS.Workbook();
const sheet = source.addWorksheet('Styles');
sheet.getCell('A1').value = 42;
sheet.getCell('A1').font = { bold: true };
sheet.getCell('A1').numFmt = '0.00';
sheet.getCell('B1').value = new Date(Date.UTC(2020, 0, 2));
sheet.getCell('B1').numFmt = 'yyyy-mm-dd';
sheet.getRow(3).font = { italic: true };
sheet.getCell('A3').value = 7;
sheet.getCell('A3').numFmt = '0.000';
const archive = await source.xlsx.writeBuffer();
const files = unzipSync(archive);
const worksheetXml = strFromU8(files['xl/worksheets/sheet1.xml']);
assert.match(worksheetXml, /<c r="A1" s="\d+"/);

function cell(item) {
  const value = item.value;
  return {
    value: value instanceof Date ? value.toISOString() : value,
    bold: item.font?.bold ?? false,
    italic: item.font?.italic ?? false,
    numFmt: item.numFmt ?? null,
  };
}

async function observe(WorksheetReader, owner, key, mode, api) {
  const options = { worksheets: 'emit', ...(mode === undefined ? {} : { styles: mode }) };
  const instance = new WorksheetReader({
    workbook: owner,
    id: 1,
    [key]: Readable.from([worksheetXml]),
    options,
  });
  const rows = [];
  const record = (row) => rows.push([row.number, [1, 2].map((col) => cell(row.getCell(col)))]);
  if (api === 'iterate') for await (const row of instance) record(row);
  else {
    instance.on('row', record);
    instance.on('finished', () => rows.push('finished'));
    await instance.read();
  }
  return rows;
}

let count = 0;
let plain = 0;
const baselines = new Map();
const input = metadataFirst(archive);
for (const Reader of libraries) {
  const WorksheetReader = await realWorksheetReader(Reader);
  for (const ownerMode of ['cache', 'ignore', 'plain']) {
    const owner =
      ownerMode === 'plain'
        ? new Reader.Workbook()
        : new Reader.stream.xlsx.WorkbookReader(Readable.from([input]), { styles: ownerMode });
    if (ownerMode !== 'plain') await owner.read();
    for (const key of Reader === ExcelJS ? ['iterator'] : ['iterator', 'entry']) {
      for (const mode of [undefined, 'cache', 'ignore'])
        for (const api of ['iterate', 'events']) {
          const label = `${Reader === ExcelJS ? 'ExcelJS' : 'ExcelTS'}/${ownerMode}/${key}/${mode ?? 'omitted'}/${api}`;
          const read = () => observe(WorksheetReader, owner, key, mode, api);
          if (ownerMode === 'plain') {
            if (Reader === ExcelJS)
              await assert.rejects(read(), { name: 'TypeError', message: /getStyleModel/ }, label);
            else if (mode === 'cache') await assert.rejects(read(), { code: 'DATA' }, label);
            else assert.deepEqual(await read(), baselines.get('ignore/' + api), label);
            plain++;
            continue;
          }
          const actual = await read();
          const id = ownerMode + '/' + api;
          if (api === 'events') assert.equal(actual.at(-1), 'finished', label);
          assert.equal(actual.length, api === 'events' ? 3 : 2, label);
          if (Reader === ExcelJS && mode === undefined) {
            const cached = ownerMode === 'cache';
            const [[, [number, date]], [, [other]]] = actual;
            assert.equal(number.bold, cached, label);
            assert.equal(number.numFmt, cached ? '0.00' : null, label);
            assert.equal(date.value, cached ? '2020-01-02T00:00:00.000Z' : 43832, label);
            assert.equal(other.italic, cached, label);
            assert.equal(other.numFmt, cached ? '0.000' : null, label);
            baselines.set(id, actual);
          }
          assert.deepEqual(actual, baselines.get(id), label);
          count++;
        }
    }
  }
}
assert.equal(count, 12 * (referenceOnly ? 1 : 3));
assert.equal(plain, 6 * (referenceOnly ? 1 : 3));
console.log(`Verified ${count} direct style reads and ${plain} plain owner outcomes`);
