// Compare merged ranges through Row.splice with ExcelJS 4.4.0.
// Usage: node test/compare-row-splice-merges.mjs /tmp/excelts-reference [--reference]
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
  ['delete A3', 1, 1, [], ['Title', 'last', 'last', 'last', null, null]],
  ['insert B3', 2, 0, ['inserted'], [null, null, null, null, 'Title', 'last']],
  [
    'growing replacement before D3',
    2,
    1,
    ['inserted', 'inserted'],
    ['inserted', null, null, null, 'Title', 'last'],
  ],
  [
    'shrinking replacement before D3',
    2,
    2,
    ['inserted'],
    ['Title', 'last', 'last', 'last', null, null],
  ],
  [
    'equal-size replacement before D3',
    2,
    1,
    ['inserted'],
    [null, 'Title', 'Title', 'Title', 'last', null],
  ],
];

async function exercise([writerName, Writer], [label, start, count, insert, referenceValues]) {
  const book = new Writer.Workbook();
  const sheet = book.addWorksheet('RowSpliceMerge');
  sheet.mergeCells('D3:F3');
  sheet.getCell('D3').value = 'Title';
  sheet.getCell('G3').value = 'last';
  sheet.getCell('D5').value = 'other row';
  sheet.getRow(3).splice(start, count, ...insert);

  const net = insert.length - count;
  const titleCol = 4 + net;
  const lastCol = 7 + net;
  const titleAddress = `${String.fromCharCode(64 + titleCol)}3`;
  const lastAddress = `${String.fromCharCode(64 + lastCol)}3`;
  const expectedRange = `${titleAddress}:${String.fromCharCode(66 + titleCol)}3`;
  const bytes = await book.xlsx.writeBuffer();
  for (const [readerName, Reader] of libraries) {
    const loaded = await new Reader.Workbook().xlsx.load(bytes);
    const out = loaded.getWorksheet('RowSpliceMerge');
    if (writerName === 'ExcelJS') {
      // ExcelJS leaves the merge at D3:F3 even when the row cells move.
      assert.deepEqual(
        out.model.merges,
        ['D3:F3'],
        `${label}: ExcelJS merge after ${readerName} reload`,
      );
      const observed = ['C3', 'D3', 'E3', 'F3', 'G3', 'H3'].map(
        (address) => out.getCell(address).value ?? null,
      );
      assert.deepEqual(
        observed,
        referenceValues,
        `${label}: exact ExcelJS values after ${readerName} reload`,
      );
    } else {
      assert.deepEqual(
        out.model.merges,
        [expectedRange],
        `${label}: ExcelTS merge after ${readerName} reload`,
      );
      assert.equal(
        out.getCell(titleAddress).value,
        'Title',
        `${label}: ExcelTS title after ${readerName} reload`,
      );
      assert.equal(
        out.getCell(lastAddress).value,
        'last',
        `${label}: ExcelTS last after ${readerName} reload`,
      );
      const secondSave = await loaded.xlsx.writeBuffer();
      for (const [, Next] of libraries) {
        const grid = (await new Next.Workbook().xlsx.load(secondSave)).getWorksheet(
          'RowSpliceMerge',
        );
        assert.deepEqual(grid.model.merges, [expectedRange]);
        assert.equal(grid.getCell(3, titleCol + 2).master.address, titleAddress);
        assert.equal(grid.getCell(3, titleCol + 2).value, 'Title');
        assert.equal(grid.getCell(lastAddress).value, 'last');
        assert.equal(grid.getCell('D5').value, 'other row');
      }
    }
    assert.equal(
      out.getCell('D5').value,
      'other row',
      `${label}: unrelated row after ${readerName} reload`,
    );
  }
}

for (const library of libraries) for (const testCase of cases) await exercise(library, testCase);

console.log(
  `Verified ${cases.length} Row.splice merge cases across ${libraries.length ** 2} writer/reader pairs and ${ExcelTS ? cases.length * libraries.length ** 2 : 0} ExcelTS second reads`,
);
