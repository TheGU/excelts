#!/usr/bin/env node
// Compare built-in and custom number formats across XLSX writers and readers.
// Usage: node test/compare-builtin-formats.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { Readable } from 'node:stream';
import { unzipSync, zipSync } from 'fflate';
import { metadataFirst } from './reader-fixture.mjs';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(prefix, 'package.json'));
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');
const ExcelJS = requireRef('exceljs');
const libraries = referenceOnly ? [ExcelJS] : [ExcelJS, await import('@thegu/excelts')];

const formats = [
  [1, '0'],
  [2, '0.00'],
  [3, '#,##0'],
  [4, '#,##0.00'],
  [9, '0%'],
  [10, '0.00%'],
  [11, '0.00E+00'],
  [12, '# ?/?'],
  [13, '# ??/??'],
  [14, 'mm-dd-yy'],
  [15, 'd-mmm-yy'],
  [16, 'd-mmm'],
  [17, 'mmm-yy'],
  [18, 'h:mm AM/PM'],
  [19, 'h:mm:ss AM/PM'],
  [20, 'h:mm'],
  [21, 'h:mm:ss'],
  [22, 'm/d/yy "h":mm'],
  [37, '#,##0 ;(#,##0)'],
  [38, '#,##0 ;[Red](#,##0)'],
  [39, '#,##0.00 ;(#,##0.00)'],
  [40, '#,##0.00 ;[Red](#,##0.00)'],
  [45, 'mm:ss'],
  [46, '[h]:mm:ss'],
  [47, 'mmss.0'],
  [48, '##0.0E+0'],
  [49, '@'],
  [164, 'm/d/yy h:mm'],
  [165, '[>=100]0.00;0.00'],
];
// General is also the implicit default, so check its ID separately.
if (!referenceOnly) {
  const { builtinFormatCode, builtinFormatId } = await import('../lib/xlsx/number-formats.js');
  for (const [id, code] of [[0, 'General'], ...formats]) {
    if (id >= 164) continue;
    assert.equal(builtinFormatId(code), id);
    assert.equal(builtinFormatCode(id), code);
  }
}
const serial = 45292.5;

function fixture(Writer, streaming) {
  const book = streaming
    ? new Writer.stream.xlsx.WorkbookWriter({ useStyles: true })
    : new Writer.Workbook();
  const sheet = book.addWorksheet('Formats');
  for (const [index, [, numFmt]] of formats.entries()) {
    const cell = sheet.getCell(index + 1, 1);
    cell.value = serial;
    cell.numFmt = numFmt;
  }
  return { book, sheet };
}

async function write(Writer, streaming) {
  const { book, sheet } = fixture(Writer, streaming);
  if (!streaming) return book.xlsx.writeBuffer();
  sheet.commit();
  await book.commit();
  return book.stream.read();
}

function checkXml(bytes) {
  const files = unzipSync(new Uint8Array(bytes));
  const xml = new TextDecoder().decode(files['xl/styles.xml']);
  const cellXfs = /<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(xml)?.[1];
  assert.ok(cellXfs);
  const xfs = [...cellXfs.matchAll(/<xf\b([^>]*)\/?\s*>/g)].map((match) => match[1]);
  const sheet = new TextDecoder().decode(files['xl/worksheets/sheet1.xml']);
  const styleIds = [...sheet.matchAll(/<c\b[^>]*\br="A\d+"[^>]*\bs="(\d+)"/g)].map((m) =>
    Number(m[1]),
  );
  assert.equal(styleIds.length, formats.length);
  const ids = styleIds.map((styleId) => Number(/\bnumFmtId="(\d+)"/.exec(xfs[styleId])?.[1]));
  assert.deepEqual(
    ids,
    formats.map(([id]) => id),
  );
}

function checkCells(cells) {
  assert.equal(cells.length, formats.length);
  for (const [index, [id, numFmt]] of formats.entries()) {
    assert.equal(cells[index].numFmt, numFmt, `A${index + 1} format`);
    assert.equal(
      cells[index].value instanceof Date,
      (id >= 14 && id <= 22) || [45, 46, 47, 164].includes(id),
    );
    if (cells[index].value instanceof Date)
      assert.equal(cells[index].value.getTime(), Date.UTC(2024, 0, 1, 12));
    else assert.equal(cells[index].value, serial);
  }
}

async function documentRead(Reader, bytes) {
  const book = await new Reader.Workbook().xlsx.load(bytes);
  const sheet = book.getWorksheet('Formats');
  const cells = formats.map((_, index) => sheet.getCell(index + 1, 1));
  checkCells(cells);
  return book;
}

async function streamRead(Reader, bytes) {
  const input = Reader === ExcelJS ? metadataFirst(bytes) : bytes;
  const reader = new Reader.stream.xlsx.WorkbookReader(Readable.from([input]), {
    styles: 'cache',
    sharedStrings: 'cache',
  });
  const cells = [];
  for await (const sheet of reader) for await (const row of sheet) cells.push(row.getCell(1));
  checkCells(cells);
}

// Once relationships and shared strings are available, the reference stream
// can read rows before it has loaded a later style part. Exercise that order
// directly on ExcelTS and keep the reference document check on the same bytes.
if (!referenceOnly) {
  const { book, sheet } = fixture(ExcelJS, false);
  sheet.getCell('B1').value = 'Marker';
  const files = unzipSync(await book.xlsx.writeBuffer());
  const first = {};
  for (const name of [
    'xl/workbook.xml',
    'xl/_rels/workbook.xml.rels',
    'xl/sharedStrings.xml',
    'xl/worksheets/sheet1.xml',
  ]) {
    assert.ok(files[name]);
    first[name] = files[name];
  }
  const order = Buffer.from(zipSync({ ...first, ...files }));
  for (const Reader of libraries) {
    await documentRead(Reader, order);
    if (Reader !== ExcelJS) await streamRead(Reader, order);
  }
}

let transfers = 0;
let saves = 0;
let streams = 0;
for (const Writer of libraries) {
  for (const streaming of [false, true]) {
    const bytes = await write(Writer, streaming);
    checkXml(bytes);
    for (const Reader of libraries) {
      const book = await documentRead(Reader, bytes);
      transfers++;
      await streamRead(Reader, bytes);
      streams++;
      const second = await book.xlsx.writeBuffer();
      checkXml(second);
      for (const Next of libraries) {
        await documentRead(Next, second);
        saves++;
      }
    }
  }
}
console.log(
  `Verified ${formats.length} formats across ${transfers} document reads, ${streams} streaming reads and ${saves} second saves`,
);
