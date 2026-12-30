#!/usr/bin/env node
// Usage: node test/compare-selected-tabs.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

const prefix = process.argv.find((arg, i) => i > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!process.argv.includes('--reference')) libraries.push(await import('@thegu/excelts'));

const initial = {
  state: 'frozen',
  xSplit: 1,
  ySplit: 2,
  topLeftCell: 'C6',
  activeCell: 'E9',
  tabSelected: true,
};

function patchPane(bytes) {
  const files = unzipSync(bytes);
  const path = 'xl/worksheets/sheet1.xml';
  const xml = strFromU8(files[path]);
  assert.match(xml, /state="frozen"/);
  files[path] = strToU8(xml.replace('state="frozen"', 'state="frozenSplit"'));
  return Buffer.from(zipSync(files));
}

function sheetXml(bytes) {
  return strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
}

function checkView(sheet, selected) {
  const view = sheet.views[0];
  assert.equal(view.state, 'frozen');
  assert.equal(view.xSplit, 1);
  assert.equal(view.ySplit, 2);
  assert.equal(view.topLeftCell, 'C6');
  assert.equal(view.activeCell, 'E9');
  assert.equal(view.tabSelected, selected ? true : undefined);
}

async function write(Writer, streaming) {
  const book = streaming ? new Writer.stream.xlsx.WorkbookWriter() : new Writer.Workbook();
  const sheet = book.addWorksheet('Selected', { views: [{ ...initial }] });
  sheet.getCell('E9').value = 'active';
  if (!streaming) return book.xlsx.writeBuffer();
  sheet.commit();
  await book.commit();
  return book.stream.read();
}

let reads = 0,
  saves = 0;
for (const Writer of libraries) {
  for (const streaming of [false, true]) {
    const bytes = await write(Writer, streaming);
    assert.match(sheetXml(bytes), /tabSelected="1"/);
    for (const input of [bytes, patchPane(bytes)]) {
      for (const Reader of libraries) {
        const loaded = await new Reader.Workbook().xlsx.load(input);
        const selected = Reader !== ExcelJS;
        checkView(loaded.getWorksheet('Selected'), selected);
        reads++;
        const saved = await loaded.xlsx.writeBuffer();
        const xml = sheetXml(saved);
        assert.match(xml, /state="frozen"/);
        assert.equal(/tabSelected="1"/.test(xml), selected);
        for (const Next of libraries) {
          const second = await new Next.Workbook().xlsx.load(saved);
          checkView(second.getWorksheet('Selected'), selected && Next !== ExcelJS);
          saves++;
        }
      }
    }
  }
}

console.log(`Checked selected tabs and pane states in ${reads} reads and ${saves} second reads`);
