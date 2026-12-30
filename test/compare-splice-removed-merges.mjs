// Compare splices that remove a complete merged rectangle with ExcelJS 4.4.0.
// Usage: node test/compare-splice-removed-merges.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';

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
  ['row deletion', (sheet) => sheet.spliceRows(3, 2), 'E3', 'C3:D4'],
  ['column deletion', (sheet) => sheet.spliceColumns(3, 2), 'C5', 'C3:D4'],
  ['row replacement', (sheet) => sheet.spliceRows(3, 2, ['new 3'], ['new 4']), 'E5', null],
  ['column replacement', (sheet) => sheet.spliceColumns(3, 2, ['new 3'], ['new 4']), 'E5', 'C3:D4'],
  ['horizontal row splice', (sheet) => sheet.getRow(3).splice(3, 2), 'E4', 'C3:D3', 'C3:D3'],
];

async function exercise(
  [writerName, Writer],
  [label, splice, markerAddress, exceljsMerge, mergeRange = 'C3:D4'],
) {
  const book = new Writer.Workbook();
  const sheet = book.addWorksheet('RemovedMerge');
  sheet.mergeCells(mergeRange);
  sheet.getCell(mergeRange.split(':')[0]).value = 'merged';
  sheet.getCell(label === 'horizontal row splice' ? 'E4' : 'E5').value = 'marker';
  splice(sheet);
  assert.deepEqual(sheet.model.merges, writerName === 'ExcelJS' ? [mergeRange] : []);
  assert.equal(sheet.getCell(markerAddress).value, 'marker');

  const bytes = await book.xlsx.writeBuffer();
  const xml = strFromU8(unzipSync(new Uint8Array(bytes))['xl/worksheets/sheet1.xml']);
  const hasMergeXml = xml.includes(`<mergeCell ref="${mergeRange}"`);
  const expectedMerge = writerName === 'ExcelJS' && exceljsMerge ? [exceljsMerge] : [];
  assert.equal(hasMergeXml, expectedMerge.length > 0, `${label}: ${writerName} merge XML`);

  for (const [readerName, Reader] of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    const out = copy.getWorksheet('RemovedMerge');
    assert.equal(
      out.getCell(markerAddress).value,
      'marker',
      `${label}: ${writerName} writer, ${readerName} marker`,
    );
    assert.deepEqual(
      out.model.merges,
      expectedMerge,
      `${label}: ${writerName} writer, ${readerName} merges`,
    );
    const secondSave = await copy.xlsx.writeBuffer();
    const reloaded = await new Reader.Workbook().xlsx.load(secondSave);
    assert.equal(
      reloaded.getWorksheet('RemovedMerge').getCell(markerAddress).value,
      'marker',
      `${label}: ${readerName} second-save marker`,
    );
    assert.deepEqual(
      reloaded.getWorksheet('RemovedMerge').model.merges,
      expectedMerge,
      `${label}: ${readerName} second-save merges`,
    );
    const secondXml = strFromU8(unzipSync(new Uint8Array(secondSave))['xl/worksheets/sheet1.xml']);
    assert.equal(
      secondXml.includes(`<mergeCell ref="${mergeRange}"`),
      expectedMerge.length > 0,
      `${label}: ${readerName} second-save merge XML`,
    );
  }
}

for (const library of libraries) for (const testCase of cases) await exercise(library, testCase);
console.log(
  `Verified ${cases.length} complete-merge splice cases across ${libraries.length} writer(s)`,
);
