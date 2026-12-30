#!/usr/bin/env node
// Compare worksheet column extents after public column edits with ExcelJS 4.4.0.
// Usage: node test/compare-column-extents.mjs /tmp/excelts-reference [--reference]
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

const scenarios = [
  ['populated', (sheet) => sheet.addRow(['seed-A', 'seed-B', 'seed-C'])],
  ['metadata-only', () => {}],
  [
    'sparse',
    (sheet) => {
      sheet.getCell('A3').value = 'sparse-A';
      sheet.getCell('C3').value = 'sparse-C';
    },
  ],
];

// Never call getColumn to collect the pre-save observations. It creates
// precisely the spare handles we want to measure.
function view(sheet, anchors) {
  const columns = sheet.columns;
  assert.deepEqual(
    columns.map((c) => c.number),
    Array.from({ length: columns.length }, (_, i) => i + 1),
  );
  anchors.forEach((c, i) => assert.equal(c, columns[i]));
  return {
    actualColumnCount: sheet.actualColumnCount,
    columnCount: sheet.columnCount,
    widths: columns.map((column) => column.width),
  };
}

function edit(sheet, anchors) {
  const input = (text) => Array.from({ length: sheet.rowCount }, () => text);
  sheet.spliceColumns(2, 0, input('insert-B'));
  const afterInsert = view(sheet, anchors);
  assert.equal(afterInsert.widths.length, sheet.rowCount ? 5 : 4);
  const grown = sheet.columns.slice();
  sheet.spliceColumns(2, 1);
  const afterDelete = view(sheet, grown);
  assert.equal(afterDelete.widths.length, grown.length + 1);
  sheet.spliceColumns(3, 1, input('replace-C1'), input('replace-C2'));
  const afterGrow = view(sheet, grown);
  sheet.spliceColumns(3, 2, input('replace-C'));
  const afterShrink = view(sheet, grown);
  sheet.spliceColumns(6, 0, input('append-F'));
  const afterRepeated = view(sheet, grown);
  return { afterInsert, afterDelete, afterGrow, afterShrink, afterRepeated };
}

function savedContents(book) {
  const sheet = book.getWorksheet('Extents');
  const rows = [];
  sheet.eachRow((row, n) => {
    const cells = [];
    row.eachCell((cell, col) => cells.push([col, cell.value]));
    rows.push([n, cells]);
  });
  return {
    rows,
    actualColumnCount: sheet.actualColumnCount,
    columnCount: sheet.columnCount,
    widths: Array.from({ length: 6 }, (_, i) => sheet.getColumn(i + 1).width),
  };
}

async function run([name, Writer], [scenario, seed]) {
  const book = new Writer.Workbook();
  const sheet = book.addWorksheet('Extents');
  sheet.columns = [{ width: 12 }, { width: 13 }, { width: 14 }];
  seed(sheet);
  const anchors = sheet.columns.slice();
  const initial = view(sheet, anchors);
  const edited = edit(sheet, anchors);
  const bytes = await book.xlsx.writeBuffer();
  return { name, scenario, initial, edited, bytes };
}

// Vary row width independently of the explicit definitions, including
// metadata-only sheets and edits past the final occupied column.
let layouts = 0;
for (const width of [0, 1, 3, 5]) {
  for (let start = 1; start <= 5; start++) {
    for (let remove = 0; remove <= 3; remove++) {
      for (let insert = 0; insert <= 3; insert++) {
        if (!remove && !insert) continue;
        let expected;
        for (const [name, Library] of libraries) {
          const sheet = new Library.Workbook().addWorksheet();
          sheet.columns = [12, 13, 14].map((width) => ({ width }));
          const anchors = sheet.columns.slice();
          if (width) sheet.getCell(1, width).value = 'tail';
          const inputs = Array.from({ length: insert }, () => (width ? ['new'] : []));
          sheet.spliceColumns(start, remove, ...inputs);
          const actual = view(sheet, anchors);
          expected ??= actual;
          assert.deepEqual(
            actual,
            expected,
            `${name} width=${width} start=${start} remove=${remove} insert=${insert}`,
          );
        }
        layouts++;
      }
    }
  }
}

let transfers = 0;
let secondReads = 0;
for (const scenario of scenarios) {
  const results = [];
  for (const writer of libraries) results.push(await run(writer, scenario));
  if (results.length === 2) {
    assert.deepEqual(results[1].initial, results[0].initial, `${scenario[0]} initial extents`);
    assert.deepEqual(results[1].edited, results[0].edited, `${scenario[0]} edited extents`);
  }
  let expected;
  for (const result of results) {
    for (const [readerName, Reader] of libraries) {
      const loaded = await new Reader.Workbook().xlsx.load(result.bytes);
      const observed = savedContents(loaded);
      expected ??= observed;
      const label = `${scenario[0]} ${result.name} to ${readerName}`;
      assert.deepEqual(observed, expected, label);
      const saved = await loaded.xlsx.writeBuffer();
      for (const [nextName, Next] of libraries) {
        const reloaded = await new Next.Workbook().xlsx.load(saved);
        assert.deepEqual(savedContents(reloaded), expected, `${label} to ${nextName}`);
        secondReads++;
      }
      transfers++;
    }
  }
}
console.log(
  `Verified ${layouts} layouts and column extents for ${scenarios.length} scenarios, ${transfers} transfers and ${secondReads} second reads`,
);
