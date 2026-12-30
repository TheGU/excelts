// A field set through a cell, row or column. ExcelJS 4.4.0 changes every cell
// that shares the format after a load. ExcelTS changes only the target.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const [prefix] = process.argv.slice(2);
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const { default: ExcelTS } = await import('@thegu/excelts');

const red = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFF0000' } };
const all = 'A1 B1 C1 A2 B2 C2 A3 B3 C3';

async function source({ Workbook }) {
  const sheet = new Workbook().addWorksheet('S');
  for (let n = 1; n <= 3; n++) sheet.getColumn(n).numFmt = '0.00';
  sheet.addRows([
    [1, 2, 3],
    [4, 5, 6],
    [7, 8, 9],
  ]);
  return sheet.workbook.xlsx.writeBuffer();
}
function cells(sheet, matches) {
  const found = [];
  sheet.eachRow((row) => row.eachCell((cell) => matches(cell) && found.push(cell.address)));
  return found.join(' ');
}

const setters = [
  ['cell', (sheet) => sheet.getCell('B2'), 'B2'],
  ['row', (sheet) => sheet.getRow(2), 'A2 B2 C2'],
  ['column', (sheet) => sheet.getColumn(2), 'B1 B2 B3'],
];
let checked = 0;
for (const Writer of [ExcelJS, ExcelTS]) {
  const bytes = await source(Writer);
  for (const [name, target, own] of setters) {
    for (const [field, value, matches] of [
      ['fill', red, (cell) => cell.fill?.pattern === 'solid'],
      ['font', { bold: true }, (cell) => cell.font?.bold === true],
      ['numFmt', '0%', (cell) => cell.numFmt === '0%'],
    ])
      for (const Library of [ExcelJS, ExcelTS]) {
        const book = await new Library.Workbook().xlsx.load(bytes);
        const sheet = book.getWorksheet('S');
        target(sheet)[field] = value;
        const expected = Library === ExcelJS ? all : own;
        assert.equal(cells(sheet, matches), expected, `${name}.${field}`);
        const saved = await book.xlsx.writeBuffer();
        for (const Reader of [ExcelJS, ExcelTS]) {
          const copy = (await new Reader.Workbook().xlsx.load(saved)).getWorksheet('S');
          assert.equal(cells(copy, matches), expected, `saved ${name}.${field}`);
          checked++;
        }
      }
  }
  // Edits of the style object reach every sharing cell in both libraries. A
  // style that callers copy or derive first is independent in both.
  for (const Library of [ExcelJS, ExcelTS]) {
    const filled = (cell) => cell.fill?.pattern === 'solid';
    for (const [derive, expected] of [
      [(style) => style, all],
      [Object.create, 'B2'],
      [(style) => ({ ...style }), 'B2'],
      [structuredClone, 'B2'],
    ]) {
      const book = await new Library.Workbook().xlsx.load(bytes);
      const sheet = book.getWorksheet('S');
      const cell = sheet.getCell('B2');
      cell.style = derive(cell.style);
      cell.style.fill = red;
      assert.equal(cells(sheet, filled), expected);
      const copy = await new ExcelJS.Workbook().xlsx.load(await book.xlsx.writeBuffer());
      assert.equal(cells(copy.getWorksheet('S'), filled), expected);
      assert.equal(copy.getWorksheet('S').getCell('B2').numFmt, '0.00');
      checked++;
    }
    for (const nothing of [false, null, undefined, 0, '']) {
      const book = await new Library.Workbook().xlsx.load(bytes);
      const sheet = book.getWorksheet('S');
      sheet.getCell('A1').style = nothing;
      const own = { font: { bold: true }, numFmt: nothing };
      sheet.getCell('A2').style = own;
      sheet.getRow(5).style = nothing;
      sheet.getColumn(3).style = nothing;
      const copy = await new ExcelJS.Workbook().xlsx.load(await book.xlsx.writeBuffer());
      const out = copy.getWorksheet('S');
      assert.equal(out.getCell('A1').numFmt, undefined);
      assert.equal(out.getCell('A2').numFmt, undefined);
      assert.equal(out.getCell('A2').font.bold, true);
      assert.equal(out.getCell('C1').numFmt, '0.00');
      assert.equal(out.getColumn(3).numFmt, undefined);
      checked++;
    }
  }
}
console.log(`Verified ${checked} style setters, derived styles and falsy styles`);
