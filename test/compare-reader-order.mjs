#!/usr/bin/env node
// Compare streaming reader ordering when workbook relationships appear late.
// Usage: node test/compare-reader-order.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { Readable } from 'node:stream';
import { unzipSync, zipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!referenceOnly) libraries.push(await import('@thegu/excelts'));

const first = 'xl/worksheets/sheet1.xml';
const second = 'xl/worksheets/sheet2.xml';
const rels = 'xl/_rels/workbook.xml.rels';
function reordered(bytes, late) {
  const parts = unzipSync(bytes);
  const order = [
    'xl/workbook.xml',
    'xl/sharedStrings.xml',
    ...(late ? [first, 'xl/styles.xml', rels] : [rels, first, 'xl/styles.xml']),
    second,
  ];
  const leading = Object.fromEntries(order.map((path) => [path, parts[path]]));
  const result = Buffer.from(zipSync({ ...leading, ...parts }));
  assert.deepEqual(Object.keys(unzipSync(result)).slice(0, order.length), order);
  return result;
}

async function observe(Reader, bytes, options, api) {
  const reader = new Reader(Readable.from([bytes]), options);
  const timeline = [];
  reader.on('entry', ({ type, id }) => timeline.push([type, id, Boolean(reader.workbookRels)]));
  const sheetStart = (sheet) => timeline.push([sheet.name, Boolean(reader.workbookRels)]);
  const visit = (row) => timeline.push([row.number, row.getCell(1).value]);
  if (api === 'parse') {
    for await (const event of reader.parse()) {
      if (event.eventType !== 'worksheet') continue;
      sheetStart(event.value);
      for await (const row of event.value) visit(row);
    }
  } else {
    reader.on('worksheet', (sheet) => {
      sheetStart(sheet);
      sheet.on('row', visit);
    });
    await reader.read();
  }
  assert.deepEqual(
    reader.sharedStrings,
    options.sharedStrings === 'cache' ? ['First', 'Second'] : undefined,
  );
  return timeline;
}

function expected(late, { worksheets, sharedStrings }) {
  const sheet = (id, name) => [
    ['worksheet', String(id), true],
    ...(worksheets === 'emit'
      ? [
          [name, true],
          [1, sharedStrings === 'cache' ? name : { sharedString: id - 1 }],
        ]
      : []),
  ];
  const a = sheet(1, 'First'),
    b = sheet(2, 'Second'),
    styles = ['styles', undefined, !late];
  const suffix =
    sharedStrings !== 'cache'
      ? [styles, ...a, ...b]
      : late
        ? [styles, ...b, ...a]
        : [...a, styles, ...b];
  return [['workbook', undefined, false], ['shared-strings', undefined, false], ...suffix];
}

let referenceCount = 0,
  currentCount = 0;
for (const Writer of libraries) {
  const source = new Writer.Workbook();
  for (const name of ['First', 'Second']) source.addWorksheet(name).getCell('A1').value = name;
  const archive = await source.xlsx.writeBuffer({ useSharedStrings: true });
  for (const lib of libraries) {
    const Reader = lib.stream.xlsx.WorkbookReader;
    assert.deepEqual(Reader.Options, ExcelJS.stream.xlsx.WorkbookReader.Options);
    assert.deepEqual(
      Object.entries(new Reader('example.xlsx').options),
      Object.entries(new ExcelJS.stream.xlsx.WorkbookReader('example.xlsx').options),
    );
    for (const late of [false, true]) {
      const bytes = reordered(archive, late);
      for (const sharedStrings of ['cache', 'ignore', 'emit'])
        for (const worksheets of ['emit', 'ignore'])
          for (const api of ['parse', 'read']) {
            // ExcelJS opens a deferred sheet and deletes its temporary file even
            // if it never yields a reader. This can cause an unhandled ENOENT.
            if (lib === ExcelJS && worksheets === 'ignore' && (late || sharedStrings !== 'cache'))
              continue;
            const options = { entries: 'emit', worksheets, sharedStrings };
            assert.deepEqual(
              await observe(Reader, bytes, options, api),
              expected(late, options),
              JSON.stringify({
                reader: lib === ExcelJS ? 'ExcelJS' : 'ExcelTS',
                late,
                api,
                ...options,
              }),
            );
            if (lib === ExcelJS) referenceCount++;
            else currentCount++;
          }
    }
  }
}
console.log(
  'Verified ' +
    referenceCount +
    ' ExcelJS and ' +
    currentCount +
    ' ExcelTS timelines and five ordered option lists',
);
