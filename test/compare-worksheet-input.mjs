#!/usr/bin/env node
// Compare direct streaming WorksheetReader inputs with ExcelJS 4.4.0.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { Readable, Stream } from 'node:stream';
import { metadataFirst } from './reader-fixture.mjs';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!referenceOnly) libraries.push(await import('excelts'));

const xml =
  '<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>42</v></c><c r="B1" t="inlineStr"><is><t>café 東京</t></is></c></row><row r="3"><c r="A3"><v>7</v></c></row></sheetData></worksheet>';
const bytes = Buffer.from(xml);
const chunks = [bytes.subarray(0, 57), bytes.subarray(57)];

function legacyStream(parts) {
  const stream = new Stream();
  stream.readable = true;
  setImmediate(() => {
    for (const part of parts) stream.emit('data', part);
    stream.emit('end');
  });
  return stream;
}

async function realWorksheetReader(Reader) {
  const book = new Reader.Workbook();
  book.addWorksheet('First').addRow(['one']);
  const archive = await book.xlsx.writeBuffer();
  const reader = new Reader.stream.xlsx.WorkbookReader(Readable.from([metadataFirst(archive)]), {
    worksheets: 'emit',
  });
  let ctor;
  for await (const sheet of reader) {
    ctor = sheet.constructor;
    for await (const row of sheet) assert.equal(row.getCell(1).value, 'one');
  }
  if (ctor) return ctor;
  throw new Error('Expected a worksheet from the streaming workbook reader');
}

async function collect(Reader, WorksheetReader, source, asEvents, key) {
  const book = new Reader.Workbook();
  const direct = new WorksheetReader({
    workbook: book,
    id: 1,
    [key]: source,
    options: { worksheets: 'emit' },
  });
  assert.equal(direct.iterator, source, 'direct construction preserves iterator identity');
  const rows = [];
  const accept = (row) =>
    rows.push([row.number, row.getCell(1).value, row.getCell(2).value ?? null]);
  if (asEvents) {
    direct.on('row', accept);
    direct.on('error', (error) => {
      throw error;
    });
    await direct.read();
  } else {
    for await (const row of direct) accept(row);
  }
  return rows;
}

function asIterator(parts) {
  return (async function* () {
    yield* parts;
  })();
}

const cases = [
  ['byte chunks', () => asIterator(chunks)],
  ['text chunks', () => asIterator([xml.slice(0, 59), xml.slice(59)])],
  ['mixed chunks', () => asIterator([bytes.subarray(0, 61), xml.slice(61)])],
  ['legacy readable', () => legacyStream(chunks)],
];
const expected = [
  [1, 42, 'café 東京'],
  [3, 7, null],
];
for (const Reader of libraries) {
  const WorksheetReader = await realWorksheetReader(Reader);
  for (const key of Reader === ExcelJS ? ['iterator'] : ['iterator', 'entry']) {
    for (const [name, makeSource] of cases) {
      for (const asEvents of [false, true]) {
        const actual = await collect(Reader, WorksheetReader, makeSource(), asEvents, key);
        assert.deepEqual(actual, expected, `${name}, ${asEvents ? 'events' : 'iterator'}`);
      }
    }
  }
}
console.log(
  `Verified ${cases.length} direct worksheet input forms via iteration and row events across ${libraries.length} libraries`,
);
