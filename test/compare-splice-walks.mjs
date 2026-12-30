// Compare live row.eachCell traversal while splices edit its worksheet.
// Usage: node test/compare-splice-walks.mjs /tmp/excelts-reference [--reference]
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

const edits = ['insert', 'delete', 'replace'];
const targets = ['row.splice', 'worksheet.spliceColumns'];
const cases = targets.flatMap((target) =>
  edits.flatMap((edit) =>
    [false, true].map((includeEmpty) => ({
      label: `${target} ${edit}, includeEmpty=${includeEmpty}`,
      includeEmpty,
      apply(sheet) {
        sheet.getCell('A1').value = 'a';
        sheet.getCell('C1').value = 'c';
        sheet.getCell('E1').value = 'e';
        const visited = [];
        let changed = false;
        sheet.getRow(1).eachCell({ includeEmpty }, (cell, column) => {
          assert.equal(column, cell.col);
          visited.push([column, cell.value ?? null]);
          if (changed) return;
          changed = true;
          if (target === 'row.splice') {
            if (edit === 'insert') sheet.getRow(1).splice(2, 0, 'b');
            if (edit === 'delete') sheet.getRow(1).splice(2, 1);
            if (edit === 'replace') sheet.getRow(1).splice(2, 1, 'b');
          } else {
            if (edit === 'insert') sheet.spliceColumns(2, 0, ['b']);
            if (edit === 'delete') sheet.spliceColumns(2, 1);
            if (edit === 'replace') sheet.spliceColumns(2, 1, ['b']);
          }
        });
        return visited;
      },
    })),
  ),
);

function snapshot(sheet) {
  return Array.from({ length: 8 }, (_, col) => sheet.findRow(1)?.findCell(col + 1)?.value ?? null);
}

async function run([writerName, Writer], testCase, expected) {
  const book = new Writer.Workbook();
  const sheet = book.addWorksheet('Walk');
  const visited = testCase.apply(sheet);
  assert.deepEqual(visited, expected.visited, `${testCase.label}: ${writerName} traversal`);
  assert.deepEqual(snapshot(sheet), expected.values, `${testCase.label}: ${writerName} values`);
  const bytes = await book.xlsx.writeBuffer();
  for (const [readerName, Reader] of readers) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    assert.deepEqual(
      snapshot(copy.getWorksheet('Walk')),
      expected.values,
      `${testCase.label}: ${writerName} writer, ${readerName} reader`,
    );
  }
}

for (const testCase of cases) {
  const sheet = new ExcelJS.Workbook().addWorksheet('Walk');
  const expected = { visited: testCase.apply(sheet), values: snapshot(sheet) };
  for (const writer of writers) await run(writer, testCase, expected);
}

console.log(
  `Verified ${cases.length} live splice walks across ${cases.length * writers.length ** 2} XLSX transfers`,
);
