#!/usr/bin/env node
// Compare direct worksheet column exposure and persisted definitions with ExcelJS 4.4.0.
// Usage: node test/compare-direct-columns.mjs /tmp/excelts-reference [--reference]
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

function extent(sheet) {
  const columns = sheet.columns;
  return {
    length: columns?.length ?? 0,
    numbers: columns?.map((column) => column.number) ?? [],
    widths: columns?.map((column) => column.width) ?? [],
  };
}

function observe(Writer) {
  const sheet = new Writer.Workbook().addWorksheet('Direct');
  const initial = extent(sheet);
  const directCell = sheet.getCell('D2');
  const afterGetCell = extent(sheet);
  const directColumn = sheet.columns[3];
  const sameCell = sheet.findCell(2, 4);
  const afterFindCell = extent(sheet);
  assert.equal(sameCell, directCell);
  const sameColumnAfterFind = sheet.columns[3] === directColumn;
  const exposed = sheet.columns;
  const row = sheet.addRow([1, , 3, , , 6]);
  assert.equal(exposed.length, 6);
  assert.equal(sheet.columns, exposed);
  const afterAddRow = extent(sheet);
  row.values = [7];
  const afterValuesReset = extent(sheet);
  const sameColumnAfterRowChanges = sheet.columns[3] === directColumn;
  sheet.columns = [{ width: 20 }, { width: 21 }];
  assert.notEqual(sheet.columns, exposed);
  assert.equal(exposed.length, 6);
  const afterAssignment = extent(sheet);
  const assignedReference = sheet.columns;
  const existingCell = sheet.getCell('D2');
  const afterExistingCellRead = extent(sheet);
  assert.equal(existingCell, directCell);
  assert.equal(
    sheet.columns,
    assignedReference,
    'cell read must not recreate the exposed columns list',
  );

  const findSheet = new Writer.Workbook().addWorksheet('Find');
  const findInitial = extent(findSheet);
  const missing = findSheet.findCell(2, 4);
  const findAfterMissing = extent(findSheet);
  assert.equal(missing, undefined);

  const mergeSheet = new Writer.Workbook().addWorksheet('Merge');
  const mergeInitial = extent(mergeSheet);
  mergeSheet.mergeCells('A1:D1');
  const afterMerge = extent(mergeSheet);
  mergeSheet.unMergeCells('A1:D1');
  const afterUnmerge = extent(mergeSheet);
  return {
    initial,
    afterGetCell,
    afterFindCell,
    afterAddRow,
    afterValuesReset,
    sameColumnAfterFind,
    sameColumnAfterRowChanges,
    afterAssignment,
    afterExistingCellRead,
    findInitial,
    findAfterMissing,
    mergeInitial,
    afterMerge,
    afterUnmerge,
  };
}

function checkReference(o) {
  assert.equal(o.initial.length, 0, 'a new worksheet has no exposed columns');
  assert.equal(o.afterGetCell.length, 4, 'getCell(D2) exposes four columns');
  assert.deepEqual(o.afterGetCell.numbers, [1, 2, 3, 4]);
  assert.deepEqual(o.afterFindCell, o.afterGetCell);
  assert.equal(o.afterAddRow.length, 6, 'adding a sparse row to F exposes six columns');
  assert.equal(o.afterValuesReset.length, 6, 'resetting row values keeps the exposed columns');
  assert.equal(o.sameColumnAfterFind, true);
  assert.equal(o.sameColumnAfterRowChanges, true);
  assert.equal(o.afterAssignment.length, 2);
  assert.deepEqual(o.afterAssignment.widths, [20, 21]);
  assert.deepEqual(o.afterExistingCellRead, o.afterAssignment);
  assert.equal(o.findInitial.length, 0);
  assert.deepEqual(o.findAfterMissing, o.findInitial, 'findCell does not allocate columns');
  assert.equal(o.mergeInitial.length, 0);
  assert.equal(o.afterMerge.length, 4);
  assert.equal(o.afterUnmerge.length, 4);
}

function saved(book) {
  const sheet = book.getWorksheet('Persisted');
  return {
    values: [sheet.getCell('A1').value, sheet.getCell('D2').value, sheet.getCell('F3').value],
    widths: sheet.columns.map((column) => column.width),
  };
}

async function write(Writer, streaming) {
  const book = streaming
    ? new Writer.stream.xlsx.WorkbookWriter({ useStyles: true })
    : new Writer.Workbook();
  const sheet = book.addWorksheet('Persisted');
  sheet.columns = [{ width: 11 }, { width: 12 }];
  sheet.getCell('A1').value = 'alpha';
  sheet.getCell('D2').value = 'delta';
  sheet.getCell('F3').value = 'foxtrot';
  assert.equal(sheet.columns.length, 6);
  sheet.columns[3].width = 14;
  if (streaming) {
    for (let row = 1; row <= 3; row++) sheet.getRow(row).commit();
    await book.commit();
    return book.stream.read();
  }
  return book.xlsx.writeBuffer();
}

const observations = libraries.map(([name, Library]) => [name, observe(Library)]);
checkReference(observations[0][1]);
if (observations.length === 2)
  assert.deepEqual(observations[1][1], observations[0][1], 'direct column behavior');

let transfers = 0;
let secondReads = 0;
for (const [writerName, Writer] of libraries) {
  for (const streaming of [false, true]) {
    const bytes = await write(Writer, streaming);
    let expected;
    for (const [readerName, Reader] of libraries) {
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      const observed = saved(loaded);
      expected ??= observed;
      const label = `${writerName} ${streaming ? 'streaming' : 'document'} to ${readerName}`;
      assert.deepEqual(observed, expected, label);
      assert.deepEqual(observed.values, ['alpha', 'delta', 'foxtrot'], `${label} values`);
      assert.deepEqual(
        observed.widths,
        [11, 12, undefined, 14, undefined, undefined],
        `${label} widths`,
      );
      const secondBytes = await loaded.xlsx.writeBuffer();
      for (const [nextName, Next] of libraries) {
        const reloaded = await new Next.Workbook().xlsx.load(secondBytes);
        assert.deepEqual(saved(reloaded), expected, `${label} second read by ${nextName}`);
        secondReads++;
      }
      transfers++;
    }
  }
}
console.log(
  `Verified direct columns across ${observations.length} library observations, ${transfers} transfers and ${secondReads} second reads`,
);
