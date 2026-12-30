#!/usr/bin/env node
// Compare shared whole-cell style identity across structured model transfers.
// Usage: node test/compare-model-sharing.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const libraries = ExcelTS
  ? [
      ['ExcelJS', ExcelJS],
      ['ExcelTS', ExcelTS],
    ]
  : [['ExcelJS', ExcelJS]];

function setup(Library) {
  const book = new Library.Workbook();
  const one = book.addWorksheet('One');
  const two = book.addWorksheet('Two');
  const shared = { font: { bold: true }, numFmt: '0%' };
  one.getCell('A1').style = shared;
  one.getCell('B1').style = shared;
  one.getCell('C1').style = structuredClone(shared);
  one.getCell('A2').style = shared;
  two.getCell('A1').style = shared;
  one.getCell('A1').value = 0.25;
  one.getCell('B1').value = 0.5;
  one.getCell('C1').value = 0.75;
  one.getCell('A2').value = 0.125;
  two.getCell('A1').value = 0.625;
  return book;
}

function transfer(book, kind) {
  const result = new book.constructor();
  if (kind === 'workbook') result.model = structuredClone(book.model);
  else {
    result.addWorksheet('One');
    result.addWorksheet('Two');
    if (kind === 'worksheet') {
      result.getWorksheet('One').model = structuredClone(book.getWorksheet('One').model);
      result.getWorksheet('Two').model = structuredClone(book.getWorksheet('Two').model);
    } else {
      for (const name of ['One', 'Two']) {
        const from = book.getWorksheet(name),
          to = result.getWorksheet(name);
        for (const rowNumber of [1, 2]) {
          if (name === 'Two' && rowNumber === 2) continue;
          to.getRow(rowNumber).model = structuredClone(from.getRow(rowNumber).model);
        }
      }
    }
  }
  return result;
}

function cells(book) {
  return ['One!A1', 'One!B1', 'One!C1', 'One!A2', 'Two!A1'].map((key) => {
    const [sheet, addr] = key.split('!');
    return book.getWorksheet(sheet).getCell(addr);
  });
}

function exercise(book, kind) {
  const [a, b, c, d, e] = cells(book);
  const links = [true, false, kind !== 'row', kind === 'workbook'];
  assert.deepEqual(
    [b, c, d, e].map((cell) => cell.style === a.style),
    links,
    kind + ' style identity',
  );
  // The setters differ. compare-style-isolation.mjs covers them.
  a.style.numFmt = '0.000';
  const expected = ['0.000', ...links.map((shared) => (shared ? '0.000' : '0%'))];
  assert.deepEqual(
    cells(book).map((cell) => cell.numFmt),
    expected,
    kind + ' edits',
  );
  return expected;
}

let transfers = 0,
  pairs = 0;
for (const kind of ['row', 'worksheet', 'workbook']) {
  for (const [name, Library] of libraries) {
    const source = setup(Library);
    const copy = transfer(source, kind);
    const expected = exercise(copy, kind);
    assert.deepEqual(
      cells(source).map((cell) => cell.numFmt),
      Array(5).fill('0%'),
    );
    const bytes = await copy.xlsx.writeBuffer();
    for (const [readerName, Reader] of libraries) {
      const label = kind + ' ' + name + ' -> ' + readerName;
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      assert.deepEqual(
        cells(loaded).map((cell) => cell.numFmt),
        expected,
        label,
      );
      const again = await new Library.Workbook().xlsx.load(await loaded.xlsx.writeBuffer());
      assert.deepEqual(
        cells(again).map((cell) => cell.numFmt),
        expected,
        label + ' -> ' + name,
      );
      pairs++;
    }
    transfers++;
  }
}
console.log(
  `Verified ${transfers} shared-style model transfers, ${pairs} XLSX reader/writer pairs and ${pairs} second saves`,
);
