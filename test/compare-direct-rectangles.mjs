#!/usr/bin/env node
// Compare dense direct merge links in buffered and streaming XLSX files.
// Usage: node test/compare-direct-rectangles.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(prefix, 'package.json'));
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');
const ExcelJS = requireRef('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];
const expectedRanges = ['C2:D2', 'F3:F4', 'H5:I6'];
const groups = [
  { master: 'C2', followers: ['D2'], value: 'horizontal' },
  { master: 'F3', followers: ['F4'], value: 'vertical' },
  { master: 'H5', followers: ['I5', 'H6', 'I6'], value: 'dense' },
];

function make(Writer, ignoreStyle, streaming) {
  const book = streaming
    ? new Writer.stream.xlsx.WorkbookWriter({ useStyles: true })
    : new Writer.Workbook();
  const sheet = book.addWorksheet('Report');
  for (const group of groups) {
    const master = sheet.getCell(group.master);
    master.value = group.value;
    master.font = { italic: true };
    for (const address of group.followers) {
      const follower = sheet.getCell(address);
      follower.font = { bold: true };
      follower.merge(master, ignoreStyle);
    }
  }
  return { book, sheet };
}

function xmlRanges(bytes) {
  const files = unzipSync(new Uint8Array(bytes));
  const xml = strFromU8(files['xl/worksheets/sheet1.xml']);
  return [...xml.matchAll(/<mergeCell ref="([^"]+)"/g)].map(([, ref]) => ref);
}

function checkBuffered(sheet, ignoreStyle, label) {
  for (const group of groups) {
    const master = sheet.getCell(group.master);
    assert.equal(master.value, group.value, `${label}: ${group.master} value`);
    assert.equal(master.font.italic, true, `${label}: master italic`);
    for (const address of group.followers) {
      const follower = sheet.getCell(address);
      assert.equal(follower.master, master, `${label}: ${address} master`);
      assert.equal(follower.value, group.value, `${label}: ${address} value`);
      assert.equal(Boolean(follower.font.bold), ignoreStyle, `${label}: ${address} bold`);
      assert.equal(Boolean(follower.font.italic), !ignoreStyle, `${label}: ${address} italic`);
    }
  }
}

function checkStreaming(sheet, label) {
  for (const group of groups) {
    assert.equal(sheet.getCell(group.master).value, group.value, `${label}: ${group.master}`);
    for (const address of group.followers) {
      const follower = sheet.getCell(address);
      assert.equal(follower.value, null, `${label}: ${address} value`);
      assert.equal(follower.isMerged, false, `${label}: ${address} unmerged`);
    }
  }
}

let transfers = 0;
let streamReads = 0;
for (const ignoreStyle of [false, true]) {
  for (const Writer of libraries) {
    const name = Writer === ExcelJS ? 'ExcelJS' : 'ExcelTS';
    const { book, sheet } = make(Writer, ignoreStyle, false);
    checkBuffered(sheet, ignoreStyle, `${name} before save`);
    const bytes = await book.xlsx.writeBuffer();
    assert.deepEqual(xmlRanges(bytes), expectedRanges, `${name} merge rectangles`);
    for (const Reader of libraries) {
      const readerName = Reader === ExcelJS ? 'ExcelJS' : 'ExcelTS';
      const restored = await new Reader.Workbook().xlsx.load(bytes);
      checkBuffered(restored.getWorksheet('Report'), ignoreStyle, `${name} to ${readerName}`);
      const second = await restored.xlsx.writeBuffer();
      assert.deepEqual(xmlRanges(second), expectedRanges, `${name} to ${readerName} second save`);
      const final = await new (ExcelTS ?? ExcelJS).Workbook().xlsx.load(second);
      checkBuffered(
        final.getWorksheet('Report'),
        ignoreStyle,
        `${name} to ${readerName} second read`,
      );
      transfers++;
    }
  }
  for (const Writer of libraries) {
    const name = Writer === ExcelJS ? 'ExcelJS' : 'ExcelTS';
    const { book } = make(Writer, ignoreStyle, true);
    await book.commit();
    const bytes = book.stream.read();
    assert.deepEqual(xmlRanges(bytes), [], `${name} streaming omits merge rectangles`);
    for (const Reader of libraries) {
      const readerName = Reader === ExcelJS ? 'ExcelJS' : 'ExcelTS';
      const restored = await new Reader.Workbook().xlsx.load(bytes);
      checkStreaming(restored.getWorksheet('Report'), `${name} stream to ${readerName}`);
      streamReads++;
    }
  }
}
console.log(
  referenceOnly
    ? 'Verified ExcelJS direct merge rectangles and streaming omission'
    : `Verified direct merge rectangles across ${transfers} buffered transfers and ${streamReads} streaming reads`,
);
