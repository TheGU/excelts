// Compare sparse merged worksheet queries and XLSX dimension metadata.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { unzipSync, strFromU8 } from 'fflate';
import * as ExcelTS from 'excelts';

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
    rows.push([row.hasValues, row.cellCount, row.actualCellCount, row.dimensions]);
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
