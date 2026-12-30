// Compare merged ranges shifted by row replacement with ExcelJS 4.4.0.
// Usage: node test/compare-splice-merges.mjs /tmp/excelts-reference [--reference]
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
  ['deletion', 1, 0],
  ['shrinking replacement', 3, 1],
  ['growing replacement', 1, 3],
];
const referenceRanges = [[], [], ['C7:D8']];

async function exercise([writerName, Writer], [label, deleted, inserted], index) {
  const book = new Writer.Workbook();
  const sheet = book.addWorksheet('SpliceMerge');
  sheet.getCell('A9').value = 'footer';
  sheet.mergeCells('C4:D5');
  sheet.getCell('C4').value = 'merged';
  sheet.spliceRows(1, deleted, ...Array.from({ length: inserted }, (_, i) => [`replacement ${i}`]));

  const net = inserted - deleted;
  const footerAddress = `A${9 + net}`;
  const expectedRange = `C${4 + net}:D${5 + net}`;
  const bytes = await book.xlsx.writeBuffer();
  for (const [readerName, Reader] of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    const out = copy.getWorksheet('SpliceMerge');
    assert.equal(
      out.getCell(footerAddress).value,
      'footer',
      `${label}: ${writerName} writer, ${readerName} footer`,
    );
    const actualRanges = out.model.merges;
    if (writerName === 'ExcelJS') {
      assert.deepEqual(
        actualRanges,
        referenceRanges[index],
        `${label}: ExcelJS reference range after ${readerName} reload`,
      );
    } else {
      assert.deepEqual(
        actualRanges,
        [expectedRange],
        `${label}: ExcelTS range after ${readerName} reload`,
      );
    }
    const anchor = out.getCell(`C${4 + net}`);
    assert.equal(anchor.value, 'merged', `${label}: ${writerName} writer, ${readerName} anchor`);
    if (writerName === 'ExcelTS') {
      const follower = out.getCell(`D${5 + net}`);
      assert.equal(follower.master.address, anchor.address);
      assert.equal(follower.value, 'merged');
    }
  }
}

for (const library of libraries)
  for (let i = 0; i < cases.length; i++) await exercise(library, cases[i], i);

console.log(
  `Verified ${cases.length} merged-range row replacements across ${libraries.length ** 2} writer/reader pairs`,
);
