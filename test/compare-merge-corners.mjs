#!/usr/bin/env node
// Compare merge range normalization and round trip behavior.
// Usage: node test/compare-merge-corners.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

const cases = [
  { name: 'reversed-a1', args: ['B2', 'A1'], top: 1, left: 1, bottom: 2, right: 2 },
  { name: 'reversed-range', args: ['C5:A3'], top: 3, left: 1, bottom: 5, right: 3 },
  { name: 'crossed-range', args: ['C3:A5'], top: 3, left: 1, bottom: 5, right: 3 },
  { name: 'absolute-reversed', args: ['$C$5:$A$3'], top: 3, left: 1, bottom: 5, right: 3 },
  { name: 'absolute-a1', args: ['$A$1:$B$2'], top: 1, left: 1, bottom: 2, right: 2 },
  { name: 'crossed-axes', args: [3, 4, 1, 2], top: 1, left: 2, bottom: 3, right: 4 },
  { name: 'numeric-bounds', args: [1, 1, 2, 2], top: 1, left: 1, bottom: 2, right: 2 },
  { name: 'string-bounds', args: ['A1', 'B2'], top: 1, left: 1, bottom: 2, right: 2 },
  { name: 'tuple-numeric', args: [[2, 2, 1, 1]], top: 1, left: 1, bottom: 2, right: 2 },
  { name: 'tuple-string', args: [['C5', 'A3']], top: 3, left: 1, bottom: 5, right: 3 },
];
const methods = ['mergeCells', 'mergeCellsWithoutStyle'];

function check(sheet, c, merged) {
  const masterAddress = sheet.getCell(c.top, c.left).address;
  const range = `${masterAddress}:${sheet.getCell(c.bottom, c.right).address}`;
  const master = sheet.getCell(masterAddress);
  assert.equal(master.value, 'Title', `${c.name} title`);
  assert.equal(master.isMerged, merged, `${c.name} master merged state`);
  assert.equal(master.master, master, `${c.name} master identity`);
  for (let row = c.top; row <= c.bottom; row++) {
    for (let col = c.left; col <= c.right; col++) {
      const cell = sheet.getCell(row, col);
      assert.equal(cell.isMerged, merged, `${c.name} ${cell.address} merged state`);
      if (merged) assert.equal(cell.master, master, `${c.name} ${cell.address} master`);
    }
  }
  const merges = sheet.model.merges;
  assert.equal(merges.length, merged ? 1 : 0, `${c.name} merge count`);
  if (merged) {
    assert.equal(merges[0], range, `${c.name} canonical merge reference`);
  }
}

function makeBook(Lib) {
  const book = new Lib.Workbook();
  for (const c of cases) {
    for (const [methodIndex, method] of methods.entries()) {
      const sheet = book.addWorksheet(`m${methodIndex}-${c.name}`);
      sheet[method](...c.args);
      sheet.getCell(c.top, c.left).value = 'Title';
      check(sheet, c, true);
    }
    const sheet = book.addWorksheet(`unmerge-${c.name}`);
    sheet.mergeCells(...c.args);
    sheet.getCell(c.top, c.left).value = 'Title';
    sheet.unMergeCells(...c.args);
    check(sheet, c, false);
  }
  return book;
}

for (const Writer of libraries) {
  const bytes = await makeBook(Writer).xlsx.writeBuffer();
  for (const Reader of libraries) {
    const loaded = await new Reader.Workbook().xlsx.load(bytes);
    for (const c of cases) {
      for (const [methodIndex] of methods.entries()) {
        check(loaded.getWorksheet(`m${methodIndex}-${c.name}`), c, true);
      }
      check(loaded.getWorksheet(`unmerge-${c.name}`), c, false);
    }
    const secondBytes = await loaded.xlsx.writeBuffer();
    for (const Next of libraries) {
      const secondRead = await new Next.Workbook().xlsx.load(secondBytes);
      for (const c of cases) {
        for (const [methodIndex] of methods.entries()) {
          check(secondRead.getWorksheet(`m${methodIndex}-${c.name}`), c, true);
        }
        check(secondRead.getWorksheet(`unmerge-${c.name}`), c, false);
      }
    }
  }
}

console.log(
  `Verified ${cases.length} merge range forms across both merge methods and unMergeCells, ${libraries.length ** 2} transfers and ${libraries.length ** 3} second reads`,
);
