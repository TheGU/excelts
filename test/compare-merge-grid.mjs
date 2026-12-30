// Compare sparse merged worksheet queries and XLSX dimension metadata.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { unzipSync, strFromU8 } from 'fflate';
import * as ExcelTS from '@thegu/excelts';

if (!process.argv[2]) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(process.argv[2], 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');

const cases = [
  ['C1:D1', 'D1:D1'],
  ['C1:C5', 'C2:C5'],
  ['B2:D4', 'B2:D4'],
  ['B2:B2', 'A1:A1'],
];
async function probe(lib, area, value) {
  const book = new lib.Workbook();
  const sheet = book.addWorksheet('Merged');
  sheet.mergeCells(area);
  sheet.getCell(area.split(':')[0]).value = value;
  const initial = sheet.dimensions.range;
  const data = await book.xlsx.writeBuffer();
  const xml = strFromU8(unzipSync(data)['xl/worksheets/sheet1.xml']);
  const written = /<dimension ref="([^"]+)"/.exec(xml)?.[1];
  const reloaded = [];
  for (const reader of [ExcelJS, ExcelTS]) {
    const copy = await new reader.Workbook().xlsx.load(data);
    reloaded.push(copy.getWorksheet().dimensions.range);
  }
  return { initial, written, reloaded };
}
for (const [area, empty] of cases)
  for (const value of [null, 0]) {
    const expected = value === null ? empty : area;
    const result = { initial: expected, written: area, reloaded: [expected, expected] };
    for (const lib of [ExcelJS, ExcelTS]) {
      const actual = await probe(lib, area, value);
      assert.deepEqual(actual, result, area + ' with ' + value);
    }
  }
console.log('Matched merged worksheet dimensions through both readers for eight cases');

function metrics(sheet) {
  const summary = [
    sheet.rowCount,
    sheet.columnCount,
    sheet.actualRowCount,
    sheet.actualColumnCount,
  ];
  const rows = [];
  for (let n = 1; n <= sheet.rowCount; n++) {
    const row = sheet.getRow(n);
    rows.push([row.hasValues, row.cellCount, row.actualCellCount, row.dimensions, row.values]);
  }
  return { summary, rows };
}
async function counts(lib, areas, value) {
  const book = new lib.Workbook();
  const sheet = book.addWorksheet();
  for (const area of areas) {
    sheet.mergeCells(area);
    sheet.getCell(area.split(':')[0]).value = value;
  }
  const initial = metrics(sheet);
  for (const area of areas) sheet.getCell(area.split(':')[1]);
  assert.deepEqual(metrics(sheet), initial, 'access must not change counters');
  const data = await book.xlsx.writeBuffer();
  const reloaded = [];
  for (const reader of [ExcelJS, ExcelTS]) {
    const copy = await new reader.Workbook().xlsx.load(data);
    reloaded.push(metrics(copy.getWorksheet()));
  }
  return { initial, reloaded };
}
for (const areas of [...cases.map(([area]) => [area]), ['B2:D4', 'F3:G5', 'A6:A8', 'B9:D10']])
  for (const value of [null, false]) {
    const expected = await counts(ExcelJS, areas, value);
    const actual = await counts(ExcelTS, areas, value);
    assert.deepEqual(actual, expected, areas.join(','));
    const restored = structuredClone(actual.initial);
    if (areas[0] === 'B2:B2' && value === null) restored.rows[1][1] = 0;
    for (const roundTrip of actual.reloaded) assert.deepEqual(roundTrip, restored, areas.join(','));
  }
console.log('Matched row and column metrics for ten merged grids');

for (const lib of [ExcelJS, ExcelTS]) {
  const doc = new lib.Workbook();
  const sheet = doc.addWorksheet('Cleared');
  sheet.mergeCells('B2:C2');
  sheet.getCell('B2').value = { text: 'link', hyperlink: 'https://example.org/' };
  sheet.getCell('C2').value = undefined;
  const copy = await new lib.Workbook().xlsx.load(await doc.xlsx.writeBuffer());
  for (const s of [sheet, copy.getWorksheet()]) {
    assert.equal(s.getRow(2).actualCellCount, 1);
    assert.deepEqual(s.getRow(2).dimensions, { min: 3, max: 3 });
  }
  for (const streaming of [false, true]) {
    const book = streaming ? new lib.stream.xlsx.WorkbookWriter() : new lib.Workbook();
    const tab = book.addWorksheet('One');
    tab.mergeCells('B2:B2');
    assert.equal(tab.getCell('B2').isMerged, false);
    let bytes;
    if (streaming) {
      await book.commit();
      bytes = book.stream.read();
    } else bytes = await book.xlsx.writeBuffer();
    const xml = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
    assert.equal(xml.includes('<mergeCell ref="B2:B2"'), streaming);
  }
}
console.log('Matched cleared merge counters and single-cell merge output in both writing modes');

// Deterministic small grids let ExcelJS materialize every follower. Vary the
// order and overlapping projections without introducing overlapping rectangles.
let seed = 5379;
function random(limit) {
  seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
  return Math.floor((seed / 2 ** 32) * limit);
}
for (let sample = 0; sample < 150; sample++) {
  const sheets = [ExcelJS, ExcelTS].map((lib) => new lib.Workbook().addWorksheet());
  const occupied = new Set();
  for (let attempt = 0; attempt < 30; attempt++) {
    const top = random(12) + 1,
      left = random(12) + 1,
      bottom = top + random(4),
      right = left + random(4);
    const cells = [];
    for (let r = top; r <= bottom; r++) for (let c = left; c <= right; c++) cells.push(r * 100 + c);
    if (cells.some((n) => occupied.has(n))) continue;
    cells.forEach((n) => occupied.add(n));
    const value = [null, 0, false, 'data'][random(4)];
    for (const sheet of sheets) {
      sheet.mergeCells(top, left, bottom, right);
      sheet.getCell(top, left).value = value;
    }
  }
  for (let i = 0; i < 14; i++) {
    const row = random(15) + 1,
      col = random(15) + 1;
    for (const sheet of sheets) sheet.getCell(row, col);
  }
  const [reference, actual] = sheets.map((sheet) => [sheet.dimensions.range, metrics(sheet)]);
  assert.deepEqual(actual, reference, 'mixed merge sample ' + sample);
}
console.log('Matched dimensions and counts in 150 deterministic mixed grids');

function snapshots(sheet) {
  const all = sheet.getSheetValues();
  const rows = [2, 3, 4, 6, 7].map((n) => sheet.getRow(n).values);
  const columns = [2, 4, 6, 7].map((n) => sheet.getColumn(n).values);
  return { all, rows, columns };
}
async function mergedValues(lib, master) {
  const workbook = new lib.Workbook();
  const sheet = workbook.addWorksheet('Values');
  sheet.mergeCells('B2:D3');
  sheet.mergeCells('F3:G4');
  sheet.getCell('F3').value = master;
  if (master instanceof Date) sheet.getCell('F3').numFmt = 'yyyy-mm-dd';
  sheet.getCell('D6').merge(sheet.getCell('C5'));
  sheet.getCell('G7').value = 0;
  sheet.getRow(9);
  const before = snapshots(sheet);
  sheet.getCell('D2');
  sheet.getCell('G4');
  assert.deepEqual(snapshots(sheet), before, 'access changes sparse values');
  // Direct links and intentionally empty row handles have no document equivalent.
  const roundtrip = new lib.Workbook();
  const tab = roundtrip.addWorksheet('Saved');
  tab.mergeCells('B2:D3');
  tab.mergeCells('F3:G4');
  tab.getCell('F3').value = master;
  if (master instanceof Date) tab.getCell('F3').numFmt = 'yyyy-mm-dd';
  const bytes = await roundtrip.xlsx.writeBuffer();
  const restored = [];
  for (const reader of [ExcelJS, ExcelTS]) {
    const copy = (await new reader.Workbook().xlsx.load(bytes)).getWorksheet();
    restored.push(snapshots(copy));
  }
  return { before, restored };
}
for (const master of [
  null,
  0,
  false,
  'text',
  new Date('2024-05-01T00:00:00Z'),
  { formula: '1+1', result: 2 },
]) {
  const expected = await mergedValues(ExcelJS, master);
  const actual = await mergedValues(ExcelTS, master);
  assert.deepEqual(actual, expected, 'merged array snapshots');
  for (const restored of actual.restored) assert.deepEqual(restored, expected.restored[0]);
}
console.log('Matched merged row, column and worksheet values in six cases and both XLSX readers');

function duplicateExample(lib, insert) {
  const sheet = new lib.Workbook().addWorksheet('duplicateTest');
  for (const [i, name] of ['One', 'Two', 'Three', 'Four'].entries())
    sheet.getCell('A' + (i + 1)).value = name;
  sheet.duplicateRow(1, 2, insert);
  return sheet.getColumn(1).values.slice(1);
}
for (const insert of [false, true]) {
  const expected = ['One', 'One', 'One', ...(insert ? ['Two', 'Three'] : []), 'Four'];
  for (const lib of [ExcelJS, ExcelTS]) assert.deepEqual(duplicateExample(lib, insert), expected);
}

async function duplicateMerge(lib, method, insert, touched, horizontal, value) {
  const book = new lib.Workbook();
  const sheet = book.addWorksheet('Copies');
  const first = horizontal ? 'B2' : 'B1';
  sheet.getCell(first).value = value;
  sheet.getCell(first).font = { bold: true };
  if (method === 'mergeCellsWithoutStyle') sheet.getCell('C2').font = { italic: true };
  sheet[method](first + ':D2');
  sheet.getCell('A5').value = 'tail';
  if (touched) sheet.getCell('D2');
  sheet.duplicateRow(2, 2, insert);
  function observe(s) {
    const rows = [3, 4].map((n) =>
      ['B', 'C', 'D'].map((col) => {
        const cell = s.getCell(col + n);
        return [cell.value, !!cell.font?.bold, !!cell.font?.italic, cell.isMerged];
      }),
    );
    return [rows, s.getCell('D2').master.address, s.getCell(insert ? 'A7' : 'A5').value];
  }
  const results = [observe(sheet)];
  const bytes = await book.xlsx.writeBuffer();
  for (const reader of [ExcelJS, ExcelTS])
    results.push(observe((await new reader.Workbook().xlsx.load(bytes)).getWorksheet()));
  return results;
}
let copies = 0;
for (const method of ['mergeCells', 'mergeCellsWithoutStyle'])
  for (const insert of [true, false])
    for (const touched of [true, false])
      for (const horizontal of [true, false])
        for (const value of [null, false, 'One']) {
          const args = [method, insert, touched, horizontal, value];
          const expected = await duplicateMerge(ExcelJS, ...args);
          assert.deepEqual(await duplicateMerge(ExcelTS, ...args), expected, JSON.stringify(args));
          copies++;
        }
console.log('Matched README row duplication and ' + copies + ' merged copies through both readers');

function traversal(sheet, includeEmpty) {
  const rows = [],
    column = [];
  sheet.eachRow({ includeEmpty }, (row, n) => {
    const cells = [];
    row.eachCell({ includeEmpty }, (c, col) =>
      cells.push([col, c.address, c.type, c.value, c.master.address]),
    );
    rows.push([n, cells]);
  });
  sheet.getColumn(7).eachCell({ includeEmpty }, (c, n) => column.push([n, c.address, c.value]));
  return { rows, column };
}
async function traverseMerge(lib, value, touch, includeEmpty) {
  const book = new lib.Workbook();
  const sheet = book.addWorksheet();
  for (const area of ['F3:F6', 'B2:C4', 'E2:F2', 'B8:B8']) {
    sheet.mergeCells(area);
    sheet.getCell(area.split(':')[0]).value = value;
  }
  sheet.getCell('A5').value = false;
  sheet.getCell('D3').value = 0;
  if (touch) sheet.getCell('C4');
  const results = [traversal(sheet, includeEmpty)];
  const bytes = await book.xlsx.writeBuffer();
  for (const reader of [ExcelJS, ExcelTS])
    results.push(
      traversal((await new reader.Workbook().xlsx.load(bytes)).getWorksheet(), includeEmpty),
    );
  return results;
}
for (const value of [null, 'text', 0])
  for (const touch of [true, false])
    for (const includeEmpty of [false, true]) {
      const args = [value, touch, includeEmpty];
      assert.deepEqual(
        await traverseMerge(ExcelTS, ...args),
        await traverseMerge(ExcelJS, ...args),
        JSON.stringify(args),
      );
    }
console.log('Matched merged row, cell and column iteration in 12 cases through both readers');

function callbackTrace(lib) {
  const sheet = new lib.Workbook().addWorksheet('Live');
  for (const address of ['A1', 'D1', 'A5']) sheet.getCell(address).value = address;
  const first = [];
  sheet.eachRow((row) =>
    row.eachCell((cell) => {
      first.push(cell.address);
      if (cell.address === 'A1') {
        for (const address of ['H1', 'C4', 'C1', 'A6']) sheet.getCell(address).value = address;
      }
    }),
  );
  const outer = [],
    inner = [];
  sheet.eachRow((row, n) => {
    outer.push(n);
    if (n === 1) {
      sheet.eachRow((nested, j) => {
        inner.push(j);
        if (j === 1) {
          sheet.getCell('A3').value = 3;
          sheet.getCell('B2').value = 2;
          sheet.getCell('A8').value = 8;
        }
      });
    }
  });
  const column = [];
  sheet.getColumn('B').eachCell((cell, n) => {
    column.push(cell.address);
    if (n === 2) sheet.getCell('D7').value = 'new';
  });
  const original = [];
  sheet.getRow(1).eachCell((cell, n) => {
    original.push(cell.address);
    if (n === 1) sheet.getRow(1).values = ['next', 'replacement'];
  });
  return { first, outer, inner, column, original };
}
const expectedCallbacks = callbackTrace(ExcelJS);
assert.deepEqual(expectedCallbacks.first, ['A1', 'C1', 'D1', 'C4', 'A5']);
assert.deepEqual(callbackTrace(ExcelTS), expectedCallbacks);
console.log('Matched in-bounds additions, nested walks, column callbacks and row replacement');

function scatteredWrites(lib, seed) {
  const sheet = new lib.Workbook().addWorksheet('Gaps');
  const next = (limit) => {
    seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
    return 1 + (seed % limit);
  };
  for (const a of ['A1', 'F1', 'B3', 'G5', 'H10']) sheet.getCell(a).value = a;
  const trace = [];
  sheet.eachRow((row, n) => {
    for (let i = 0; i < 3; i++) sheet.getCell(next(13), next(9)).value = next(8);
    row.eachCell((cell, col) => {
      trace.push([n, col, cell.value]);
      const dest = row.getCell(next(12));
      dest.value = next(5) === 1 ? null : next(10);
    });
  });
  return trace;
}
for (let trial = 1; trial <= 100; trial++) {
  assert.deepEqual(
    scatteredWrites(ExcelTS, trial),
    scatteredWrites(ExcelJS, trial),
    'scattered writes ' + trial,
  );
}
console.log('Matched 100 deterministic callback mutation traces');
