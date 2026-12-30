// Compare retained styles through row and column splices with ExcelJS 4.4.0.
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

const nested = { color: { argb: 'FF123456' } };
const scenarios = [
  ['spliceRows-grow', 4, (sheet) => sheet.spliceRows(3, 0, ['inserted'])],
  ['spliceRows-shrink', 2, (sheet) => sheet.spliceRows(2, 1)],
  ['row-splice-grow', 1, (sheet) => sheet.getRow(1).splice(3, 0, 'inserted')],
  ['row-splice-shrink', 1, (sheet) => sheet.getRow(1).splice(2, 1)],
  ['spliceColumns-grow', 1, (sheet) => sheet.spliceColumns(3, 0, ['inserted'])],
  ['spliceColumns-shrink', 1, (sheet) => sheet.spliceColumns(2, 1)],
];

async function exercise([name, Writer], [scenario, targetRow, splice], Readers) {
  const book = new Writer.Workbook();
  const sheet = book.addWorksheet('Splices');
  const sourceAddress = scenario.startsWith('spliceRows') ? 'C3' : 'C1';
  sheet.getCell(sourceAddress).value = 'source';
  sheet.getCell(sourceAddress).style = {
    font: { bold: true },
    border: { left: { style: 'thin', ...structuredClone(nested) } },
  };
  sheet.getRow(3).font = { name: 'Row style' };
  sheet.getColumn(3).alignment = { horizontal: 'center' };
  const cellStyle = sheet.getCell(sourceAddress).style;
  const cellBorder = sheet.getCell(sourceAddress).border;
  const rowStyle = sheet.getRow(3).style;
  const columnStyle = sheet.getColumn(3).style;

  splice(sheet);
  const address = scenario.startsWith('spliceRows')
    ? `C${targetRow}`
    : scenario.endsWith('grow')
      ? 'D1'
      : 'B1';
  cellBorder.left.color.argb = 'FFABCDEF';
  cellStyle.numFmt = '0.000';
  rowStyle.font.italic = true;
  columnStyle.alignment.vertical = 'middle';

  assert.equal(sheet.getCell(address).style, cellStyle, `${name}: ${scenario} whole style`);
  assert.equal(
    sheet.getCell(address).border,
    cellBorder,
    `${name}: ${scenario} cell style identity`,
  );
  assert.equal(sheet.getCell(address).value, 'source', `${name}: ${scenario} value`);
  assert.equal(sheet.getCell(address).numFmt, '0.000', `${name}: ${scenario} number format`);
  assert.equal(
    sheet.getCell(address).border.left.color.argb,
    'FFABCDEF',
    `${name}: ${scenario} nested edit`,
  );
  if (scenario.startsWith('spliceRows'))
    assert.equal(sheet.getRow(targetRow).style, rowStyle, `${name}: row style identity`);
  if (scenario.startsWith('spliceColumns'))
    assert.equal(sheet.getColumn(address[0]).style, columnStyle, `${name}: column style identity`);

  const bytes = await book.xlsx.writeBuffer();
  for (const [readerName, Reader] of Readers) {
    const out = (await new Reader.Workbook().xlsx.load(bytes)).getWorksheet('Splices');
    assert.equal(out.getCell(address).value, 'source', `${name}: ${readerName} value`);
    assert.equal(out.getCell(address).numFmt, '0.000', `${name}: ${readerName} number format`);
    assert.equal(
      out.getCell(address).border.left.color.argb,
      'FFABCDEF',
      `${name}: ${readerName} nested edit`,
    );
    if (scenario.startsWith('spliceRows'))
      assert.equal(out.getRow(targetRow).font.italic, true, `${name}: ${readerName} row style`);
    if (scenario.startsWith('spliceColumns'))
      assert.equal(
        out.getColumn(address[0]).alignment.vertical,
        'middle',
        `${name}: ${readerName} column style`,
      );
  }
}

for (const library of libraries)
  for (const scenario of scenarios) await exercise(library, scenario, libraries);
console.log(
  `Verified ${scenarios.length} splice style cases across ${libraries.length ** 2} writer/reader pairs`,
);
