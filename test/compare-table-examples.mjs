// ExcelJS 4.4.0 README, Tables and Modifying Tables.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import * as ExcelTS from '@thegu/excelts';
import { exampleTable, changeColumn } from './table-examples.mjs';

if (!process.argv[2]) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(process.argv[2], 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS, ExcelTS];
function changeRows(table) {
  table.removeRows(0, 2);
  table.addRow([new Date('2019-08-05'), 5, 'Mid'], 5);
  table.addRow([new Date('2019-08-10'), 10, 'End']);
  table.commit();
}
function changeColumns(table) {
  table.removeColumns(1, 1);
  table.addColumn(
    {
      name: 'Letter',
      totalsRowFunction: 'custom',
      totalsRowFormula: 'ROW()',
      totalsRowResult: 6,
      filterButton: true,
    },
    ['a', 'b', 'c', 'd'],
    2,
  );
  table.commit();
}

// The two shape-dependent edits cannot run sequentially on the introductory table.
for (const edit of [changeRows, changeColumns]) {
  for (const lib of libraries) {
    const sheet = new lib.Workbook().addWorksheet();
    const table = sheet.addTable(exampleTable());
    // ExcelTS refuses values beyond the table, which ExcelJS keeps or ignores.
    // Positions follow Array.splice in both libraries.
    if (lib === ExcelTS) {
      assert.throws(() => edit(table), /Table values exceed/);
      assert.equal(sheet.getCell('B1').value, 'Amount');
      assert.equal(sheet.getCell('A2').value.toISOString(), '2019-07-20T00:00:00.000Z');
    } else if (edit === changeRows) {
      assert.throws(() => edit(table), TypeError);
    } else {
      edit(table);
      assert.equal(sheet.getCell('B1').value, 'Letter');
      assert.equal(sheet.getCell('B4').value, 'c');
      assert.equal(sheet.getCell('B5').formula, 'ROW()');
    }
  }
}

function build(lib, scenario) {
  const book = new lib.Workbook();
  const sheet = book.addWorksheet('Sales');
  const options = exampleTable();
  if (scenario === 'rows' || scenario === 'columns') {
    options.columns.push({ name: 'Region', filterButton: false });
    const count = scenario === 'rows' ? 8 : 4;
    options.rows = Array.from({ length: count }, (_, i) => [
      new Date(Date.UTC(2019, 6, 20 + i)),
      i,
      'Region' + i,
    ]);
  }
  if (scenario === 'properties') {
    sheet.getColumn('B').numFmt = '0.00';
    sheet.getCell('B2').alignment = { horizontal: 'right' };
  }
  sheet.addTable(options);
  const table = sheet.getTable('MyTable');
  if (scenario === 'headers') {
    table.headerRow = true;
    table.totalsRow = false;
    table.commit();
    assert.equal(sheet.getCell('B5').value, null);
  }
  if (scenario === 'move') {
    table.ref = 'D4';
    assert.equal(sheet.getCell('A1').value, 'Date');
    table.commit();
    assert.equal(sheet.getCell('A1').value, null);
    assert.equal(sheet.getCell('D4').value, 'Date');
  }
  if (scenario === 'rows') {
    changeRows(table);
    assert.equal(sheet.getCell('C7').value, 'Mid');
    assert.equal(sheet.getCell('C9').value, 'End');
  }
  if (scenario === 'columns') {
    changeColumns(table);
    assert.equal(sheet.getCell('C5').value, 'd');
    assert.equal(sheet.getCell('C6').result, 6);
  }
  if (scenario === 'properties') {
    const handle = sheet.getCell('B2').style;
    changeColumn(table);
    assert.equal(sheet.getCell('B2').style, handle);
    assert.equal(handle.font.bold, true);
    assert.equal(sheet.getCell('B5').result, 10);
  }
  return book;
}

function state(sheet) {
  const table = sheet.getTable('MyTable');
  const cells = [];
  sheet.eachRow((row) =>
    row.eachCell((cell) => {
      cells.push([cell.address, cell.formula ? [cell.formula, cell.result] : cell.value]);
    }),
  );
  const columns = table.model.columns.map((_, i) => {
    const column = table.getColumn(i);
    return [column.name, column.filterButton, column.totalsRowFunction ?? 'none'];
  });
  return [
    table.model.tableRef,
    table.headerRow,
    table.totalsRow,
    table.showRowStripes,
    columns,
    cells,
  ];
}

for (const scenario of ['create', 'headers', 'move', 'rows', 'columns', 'properties']) {
  const books = libraries.map((lib) => build(lib, scenario));
  const expected = state(books[0].getWorksheet());
  for (const book of books) {
    assert.deepEqual(state(book.getWorksheet()), expected, scenario);
    const bytes = await book.xlsx.writeBuffer();
    for (const reader of libraries) {
      const sheet = (await new reader.Workbook().xlsx.load(bytes)).getWorksheet('Sales');
      assert.deepEqual(state(sheet), expected, scenario);
      const table = sheet.getTable('MyTable');
      assert.equal(table.ref, reader === ExcelJS ? undefined : expected[0].split(':')[0]);
      if (scenario !== 'properties') continue;
      for (const n of [1, 2, 3, 4, 5]) {
        const cell = sheet.getCell(n, 2);
        assert.equal(cell.numFmt, '0.00');
        assert.equal(cell.font.name, 'Comic Sans MS');
        assert.equal(cell.font.bold, true);
      }
      assert.equal(sheet.getCell('B2').alignment.horizontal, 'right');
      assert.equal(table.getColumn(1).totalsRowResult, reader === ExcelJS ? undefined : 10);
    }
  }
}
console.log('Checked six table examples, two source dimension mismatches and 24 XLSX transfers');
