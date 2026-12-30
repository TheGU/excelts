// Compare live merged-cell traversal and row splices with ExcelJS 4.4.0.
// Usage: node test/compare-merge-walks.mjs /tmp/excelts-reference [--reference]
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
const writers = ExcelTS
  ? [
      ['ExcelJS', ExcelJS],
      ['ExcelTS', ExcelTS],
    ]
  : [['ExcelJS', ExcelJS]];
const readers = writers;

function walk(sheet, axis, includeEmpty, edit) {
  const visited = [];
  const record = (cell, index) => {
    assert.equal(index, axis === 'row' ? cell.col : cell.row);
    visited.push([index, cell.value]);
    if (index === 1) edit();
  };
  if (axis === 'row') sheet.getRow(1).eachCell({ includeEmpty }, record);
  if (axis === 'worksheet')
    sheet.eachRow({ includeEmpty }, (row, index) => record(row.getCell(2), index));
  if (axis === 'column') sheet.getColumn(2).eachCell({ includeEmpty }, record);
  return { visited, rowCount: sheet.rowCount };
}

const cases = [];
for (const axis of ['row', 'worksheet', 'column']) {
  for (const includeEmpty of [false, true]) {
    for (const anchor of [null, 'title']) {
      for (const unmerge of [false, true]) {
        cases.push({
          label: `${axis} anchor=${anchor}, unmerge=${unmerge}, includeEmpty=${includeEmpty}`,
          apply(sheet) {
            const horizontal = axis === 'row';
            const range = horizontal ? 'B1:D1' : 'B2:B4';
            sheet.getCell(horizontal ? 'A1' : 'B1').value = 'first';
            sheet.getCell(horizontal ? 'E1' : 'B5').value = 'last';
            if (anchor) sheet.getCell(horizontal ? 'B1' : 'B2').value = anchor;
            if (unmerge) sheet.mergeCells(range);
            return walk(sheet, axis, includeEmpty, () => {
              if (unmerge) sheet.unMergeCells(range);
              else sheet.mergeCells(range);
            });
          },
        });
      }
    }
    if (axis !== 'row')
      cases.push({
        label: `${axis} spliceRows with B4:B6 merge, includeEmpty=${includeEmpty}`,
        move: true,
        apply(sheet) {
          sheet.getCell('B1').value = 'first';
          sheet.getCell('B4').value = 'title';
          sheet.mergeCells('B4:B6');
          return walk(sheet, axis, includeEmpty, () => sheet.spliceRows(2, 2));
        },
      });
  }
}

// Read through getCell so lazy and eager followers expose the same public values.
// Only materialize the small comparison window after saving the sparse source.
function snapshot(sheet) {
  const merges = [...sheet.model.merges].sort();
  const values = [];
  for (let row = 1; row <= 6; row++) {
    for (let col = 1; col <= 5; col++) values.push(sheet.getCell(row, col).value);
  }
  return { values, merges };
}

async function run([writerName, Writer], testCase, expected) {
  const book = new Writer.Workbook();
  const sheet = book.addWorksheet('Walk');
  const result = testCase.apply(sheet);
  const label = testCase.label + ' with ' + writerName;
  assert.deepEqual(result, expected.result, label + ' traversal');
  const bytes = await book.xlsx.writeBuffer();
  // ExcelJS keeps the old rectangle in memory but emits independent values.
  // ExcelTS moves the rectangle and keeps the link in both readers.
  const live =
    testCase.move && Writer !== ExcelJS ? { ...expected.state, merges: ['B2:B4'] } : expected.state;
  const saved = testCase.move && Writer === ExcelJS ? { ...expected.state, merges: [] } : live;
  assert.deepEqual(snapshot(sheet), live, label + ' state');
  for (const [readerName, Reader] of readers) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    assert.deepEqual(snapshot(copy.getWorksheet('Walk')), saved, label + ' read by ' + readerName);
  }
}

for (const testCase of cases) {
  const sheet = new ExcelJS.Workbook().addWorksheet('Walk');
  const expected = { result: testCase.apply(sheet), state: snapshot(sheet) };
  if (testCase.move) assert.deepEqual(expected.state.merges, ['B4:B6']);
  for (const writer of writers) await run(writer, testCase, expected);
}
console.log(
  `Verified ${cases.length} live merge walks across ${cases.length * writers.length ** 2} XLSX transfers`,
);
