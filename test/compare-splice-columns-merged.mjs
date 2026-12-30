// Compare merged ranges shifted by column replacement with ExcelJS 4.4.0.
// Usage: node test/compare-splice-columns-merged.mjs /tmp/excelts-reference [--reference]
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
  ['insertion', 0, 1],
  ['deletion', 1, 0],
  ['growing replacement', 1, 2],
  ['shrinking replacement', 2, 1],
];

async function exercise([writerName, Writer], [label, removed, inserted]) {
  const book = new Writer.Workbook();
  const sheet = book.addWorksheet('SpliceMerge');
  sheet.mergeCells('C4:D5');
  sheet.getCell('C4').value = 'Title';
  sheet.getCell('F6').value = 'end';
  sheet.spliceColumns(1, removed, ...Array.from({ length: inserted }, () => ['inserted']));

  const net = inserted - removed;
  const titleAddress =
    writerName === 'ExcelJS' && net > 0
      ? 'E4'
      : writerName === 'ExcelJS' && net < 0
        ? 'B4'
        : `${String.fromCharCode(67 + net)}4`;
  const expectedRange = `${String.fromCharCode(67 + net)}4:${String.fromCharCode(68 + net)}5`;
  const endAddress = `${String.fromCharCode(70 + net)}6`;
  const bytes = await book.xlsx.writeBuffer();
  for (const [readerName, Reader] of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    const out = copy.getWorksheet('SpliceMerge');
    assert.equal(
      out.getCell(titleAddress).value,
      'Title',
      `${label}: ${writerName} writer, ${readerName} title`,
    );
    assert.equal(
      out.getCell(endAddress).value,
      'end',
      `${label}: ${writerName} writer, ${readerName} end`,
    );
    if (writerName === 'ExcelJS') {
      assert.deepEqual(
        out.model.merges,
        ['C4:D5'],
        `${label}: ExcelJS reference merge after ${readerName} reload`,
      );
    } else {
      assert.deepEqual(
        out.model.merges,
        [expectedRange],
        `${label}: ExcelTS merge after ${readerName} reload`,
      );
      const anchor = out.getCell(`${String.fromCharCode(67 + net)}4`);
      assert.equal(anchor.value, 'Title', `${label}: ExcelTS anchor after ${readerName} reload`);
      assert.equal(out.getCell(`${String.fromCharCode(68 + net)}5`).master.address, anchor.address);
      assert.equal(out.getCell(`${String.fromCharCode(68 + net)}5`).value, 'Title');
    }
  }
}

for (const library of libraries) for (const testCase of cases) await exercise(library, testCase);

console.log(
  `Verified ${cases.length} merged-range column replacements across ${libraries.length ** 2} writer/reader pairs`,
);
