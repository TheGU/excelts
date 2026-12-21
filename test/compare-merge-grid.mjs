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
