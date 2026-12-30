// Compare equal-count grid replacements before existing merges, tables, and formulas.
// Usage: node test/compare-grid-replacements.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(prefix, 'package.json'));
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');
const ExcelJS = requireRef('exceljs');
const libraries = [['ExcelJS', ExcelJS]];
if (!referenceOnly) libraries.push(['ExcelTS', (await import('@thegu/excelts')).default]);

const cases = [
  ['spliceRows', (sheet) => sheet.spliceRows(1, 1, ['row']), 'row', 'A1'],
  ['spliceColumns', (sheet) => sheet.spliceColumns(1, 1, ['col']), 'col', 'A1'],
  ['row.splice', (sheet) => sheet.getRow(4).splice(1, 1, 'cell'), 'cell', 'A4'],
];

function build(Writer) {
  const book = new Writer.Workbook();
  const sheet = book.addWorksheet('Replace');
  sheet.getCell('A1').value = 'was';
  sheet.getCell('A4').value = 'was';
  sheet.mergeCells('C4:D5');
  sheet.getCell('C4').value = 'Anchor';
  sheet.addTable({
    name: 'Items',
    ref: 'F4',
    headerRow: true,
    columns: [{ name: 'Key' }, { name: 'Units' }],
    rows: [['A', 42]],
  });
  sheet.fillFormula('I4:J5', 'G5*2', [84, 1, 2, 3]);
  return { book, sheet };
}

function check(sheet, replacement, replacedAddress, stage) {
  assert.equal(sheet.getCell(replacedAddress).value, replacement, `${stage}: replacement value`);
  assert.deepEqual(sheet.model.merges, ['C4:D5'], `${stage}: merge range`);
  const anchor = sheet.getCell('C4');
  const follower = sheet.getCell('D5');
  assert.equal(anchor.value, 'Anchor', `${stage}: merge master`);
  assert.equal(follower.value, 'Anchor', `${stage}: merge follower`);
  assert.equal(follower.isMerged, true, `${stage}: merge link`);
  assert.equal(follower.master.address, 'C4', `${stage}: merge master address`);
  assert.equal(sheet.getColumn(6).width, 17);
  const table = sheet.getTable('Items');
  assert.ok(table, `${stage}: Items table`);
  assert.equal(table.getColumn(1).name, 'Units', `${stage}: table column`);
  assert.equal(sheet.getCell('G5').value, 42, `${stage}: table value`);
  assert.equal(sheet.getCell('I4').formula, 'G5*2', `${stage}: formula master`);
  assert.equal(sheet.getCell('I4').result, 84, `${stage}: formula master result`);
  assert.equal(sheet.getCell('J5').formula, 'H6*2', `${stage}: formula follower`);
  assert.equal(sheet.getCell('J5').result, 3, `${stage}: formula follower result`);
}

for (const writer of libraries) {
  for (const [method, edit, replacement, replacedAddress] of cases) {
    const [writerName, Writer] = writer;
    const { book, sheet } = build(Writer);
    const later = sheet.getColumn(6);
    later.key = 'stockKey';
    later.width = 17;
    const body = sheet.getCell('F5');
    edit(sheet);
    assert.equal(sheet.getColumn('stockKey'), later);
    assert.equal(sheet.getCell('F5'), body);
    assert.equal(sheet.getTable('Items').model.tableRef, 'F4:G5');
    check(sheet, replacement, replacedAddress, `${writerName} ${method} before write`);
    const bytes = await book.xlsx.writeBuffer();
    for (const [readerName, Reader] of libraries) {
      const copy = await new Reader.Workbook().xlsx.load(bytes);
      check(
        copy.getWorksheet('Replace'),
        replacement,
        replacedAddress,
        `${writerName} ${method} read by ${readerName}`,
      );
    }
  }
}

console.log(
  `Verified ${cases.length} equal-count replacements across ${libraries.length ** 2} writer/reader pairs`,
);
