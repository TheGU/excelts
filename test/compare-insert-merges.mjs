// Compare intact merged ranges shifted down by row insertion with ExcelJS 4.4.0.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [['ExcelJS', ExcelJS]];
if (!referenceOnly) libraries.push(['ExcelTS', (await import('@thegu/excelts')).default]);

const cases = [
  ['insertRow', 1, (sheet) => sheet.insertRow(2, ['inserted'])],
  ['insertRows', 2, (sheet) => sheet.insertRows(2, [['first'], ['second']])],
  ['spliceRows', 2, (sheet) => sheet.spliceRows(2, 0, ['first'], ['second'])],
  ['duplicateRow', 1, (sheet) => sheet.duplicateRow(1, 1, true)],
];

async function exercise([name, Writer], [method, count, insert]) {
  const book = new Writer.Workbook();
  const sheet = book.addWorksheet('InsertMerge');
  sheet.getCell('A1').value = 'source';
  sheet.mergeCells('B2:C3');
  sheet.getCell('B2').value = 'anchor';
  sheet.getCell('B2').font = { bold: true };

  insert(sheet);

  const anchorRow = 2 + count;
  const range = `B${anchorRow}:C${anchorRow + 1}`;
  const anchor = sheet.getCell(`B${anchorRow}`);
  const follower = sheet.getCell(`C${anchorRow + 1}`);
  assert.equal(anchor.value, 'anchor', `${name}: live anchor value`);
  // ExcelJS can report a null bottom-edge value despite a live master link
  // after a two-row insertion. The value reappears on reload.
  assert.equal(
    follower.value,
    name === 'ExcelJS' && count === 2 ? null : 'anchor',
    `${name}: live follower value`,
  );
  assert.equal(follower.isMerged, true, `${name}: live follower link`);
  assert.equal(follower.master.address, `B${anchorRow}`, `${name}: live master address`);
  assert.equal(anchor.font.bold, true, `${name}: live anchor style`);
  assert.deepEqual(
    sheet.model.merges,
    name === 'ExcelJS' ? ['B2:C3'] : [range],
    `${name}: in-memory merge model after ${method}`,
  );

  const bytes = await book.xlsx.writeBuffer();
  for (const [readerName, Reader] of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    const out = copy.getWorksheet('InsertMerge');
    const loadedAnchor = out.getCell(`B${anchorRow}`);
    const loadedFollower = out.getCell(`C${anchorRow + 1}`);
    assert.deepEqual(out.model.merges, [range], `${name}: ${readerName} range`);
    assert.equal(loadedAnchor.value, 'anchor', `${name}: ${readerName} anchor value`);
    assert.equal(loadedFollower.value, 'anchor', `${name}: ${readerName} follower value`);
    assert.equal(loadedFollower.isMerged, true, `${name}: ${readerName} follower link`);
    assert.equal(loadedFollower.master.address, `B${anchorRow}`, `${name}: ${readerName} master`);
    assert.equal(loadedAnchor.font.bold, true, `${name}: ${readerName} style`);
  }
}

for (const library of libraries) {
  for (const testCase of cases) await exercise(library, testCase);
}
console.log(
  `Verified ${cases.length} merged-range insertions across ${libraries.length ** 2} writer/reader pairs`,
);
