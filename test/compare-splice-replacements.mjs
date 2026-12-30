#!/usr/bin/env node
// Compare overlapping spliceColumns replacements with ExcelJS 4.4.0.
// Usage: node test/compare-splice-replacements.mjs /tmp/excelts-reference [--reference]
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
const cases = [
  [1, 1],
  [2, 2],
  [1, 2],
  [2, 1],
];

function define(column, key) {
  column.defn = {
    key,
    header: `${key} header`,
    width: 18,
    hidden: true,
    outlineLevel: 2,
    style: { numFmt: '0.0', font: { bold: true } },
  };
}

async function write([writerName, Writer], [removed, inserted]) {
  const book = new Writer.Workbook();
  const sheet = book.addWorksheet('Replace');
  const original = [1, 2, 3, 4].map((index) => sheet.getColumn(index));
  original.forEach((column, index) => define(column, `key${index + 1}`));
  const overlap = Math.min(removed, inserted);
  const keyed = {};
  const aliases = {};
  for (let n = 2; n < 2 + overlap; n++) {
    sheet.setColumnKey(`alias${n}`, original[n - 1]);
    keyed[`key${n}`] = `original-${n}`;
    aliases[`alias${n}`] = `alias-${n}`;
  }
  sheet.addRow(['A', 'B', 'C', 'D']);

  sheet.spliceColumns(2, removed, ...Array.from({ length: inserted }, (_, i) => [`new${i + 1}`]));
  for (let i = 0; i < overlap; i++) {
    const column = sheet.getColumn(i + 2);
    assert.equal(column, original[i + 1], `${writerName}: replacement keeps live handle ${i + 2}`);
    assert.equal(column.hidden, true, `${writerName}: hidden state remains in slot ${i + 2}`);
    assert.equal(column.key, undefined, `${writerName}: declared key clears in slot ${i + 2}`);
    assert.equal(column.header, undefined, `${writerName}: header clears in slot ${i + 2}`);
    assert.equal(column.width, undefined, `${writerName}: width clears in slot ${i + 2}`);
    assert.equal(column.outlineLevel, 0, `${writerName}: outline clears in slot ${i + 2}`);
    assert.deepEqual(column.style, {}, `${writerName}: style clears in slot ${i + 2}`);
    assert.equal(
      sheet.getColumnKey(`key${i + 2}`),
      column,
      `${writerName}: original worksheet key remains`,
    );
  }

  const byKey = sheet.addRow(keyed);
  const byAlias = sheet.addRow({ ...keyed, ...aliases });
  for (let n = 2; n < 2 + overlap; n++) {
    assert.equal(sheet.getColumnKey(`alias${n}`), original[n - 1]);
    assert.equal(byKey.getCell(n).value, `original-${n}`);
    assert.equal(byAlias.getCell(n).value, `alias-${n}`);
  }
  return { writerName, bytes: await book.xlsx.writeBuffer(), overlap };
}

function checkSaved(copy, overlap, writerName, readerName, pass) {
  const sheet = copy.getWorksheet('Replace');
  for (let i = 0; i < overlap; i++) {
    assert.equal(sheet.getColumn(i + 2).hidden, true);
    assert.equal(sheet.getCell(1, i + 2).value, `new${i + 1}`);
    assert.equal(sheet.getCell(3, i + 2).value, `original-${i + 2}`);
    assert.equal(
      sheet.getCell(4, i + 2).value,
      `alias-${i + 2}`,
      `${writerName} writer, ${readerName} reader, ${pass}: keyed replacement slot ${i + 2}`,
    );
  }
}

let transfers = 0;
for (const testCase of cases) {
  for (const writer of libraries) {
    const { writerName, bytes, overlap } = await write(writer, testCase);
    for (const [readerName, Reader] of libraries) {
      const copy = await new Reader.Workbook().xlsx.load(bytes);
      checkSaved(copy, overlap, writerName, readerName, 'first read');
      const saved = await copy.xlsx.writeBuffer();
      for (const [nextName, Next] of libraries) {
        checkSaved(
          await new Next.Workbook().xlsx.load(saved),
          overlap,
          writerName,
          nextName,
          'second read',
        );
      }
      transfers++;
    }
  }
}
console.log(
  `Verified ${cases.length} overlapping column replacements across ${transfers} writer/reader transfers and ${transfers * libraries.length} second reads`,
);
