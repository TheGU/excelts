import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from '@thegu/excelts';
import { unzipSync, strFromU8, strToU8, zipSync } from 'fflate';
import { totalsTable } from './table-examples.mjs';
const sales = () => ({
  name: 'Sales',
  ref: 'B2',
  totalsRow: true,
  style: { theme: 'TableStyleDark3', showRowStripes: true },
  columns: [
    { name: 'Item' },
    { name: 'Qty', filterButton: true, totalsRowFunction: 'sum', totalsRowResult: 12 },
    { name: 'Tax', totalsRowFunction: 'custom', totalsRowFormula: 'SUM(D3:D4)' },
  ],
  rows: [
    ['x', 4, 2],
    ['y', 8, 3],
  ],
});
test('full-width table holes skip both the value and the column style on every commit', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const held = sheet.getCell('B2');
  held.value = 42;
  held.font = { italic: true };
  for (const ref of ['B3', 'B4', 'B5']) sheet.getCell(ref).value = 12;
  const first = ['A', , 'Z'];
  const table = sheet.addTable({
    name: 'Sparse',
    ref: 'A1',
    columns: [
      { name: 'Left' },
      { name: 'Qty', style: { font: { bold: true } } },
      { name: 'Right' },
    ],
    rows: [first, ['B', undefined, 'X'], ['C', null, 'Y']],
  });
  assert.equal(held.value, 42);
  assert.deepEqual(held.font, { italic: true });
  first[1] = 91;
  assert.equal(Object.hasOwn(table.rows[0], 1), false);
  table.addRow(['E', , 'F']);
  table.commit();
  assert.equal(held.value, 42);
  assert.equal(sheet.getCell('B5').value, 12);
  for (const ref of ['B3', 'B4']) {
    assert.equal(sheet.getCell(ref).value, null);
    assert.deepEqual(sheet.getCell(ref).font, { bold: true });
  }
  const copy = new Workbook();
  copy.model = book.model;
  const restored = copy.getWorksheet();
  const draft = restored.getTable('Sparse');
  for (const index of [0, 3]) assert.equal(Object.hasOwn(draft.rows[index], 1), false);
  draft.addRow(['G', , 'H']);
  draft.commit();
  assert.equal(restored.getCell('B2').value, 42);
  assert.equal(restored.getCell('B5').value, 12);
  assert.equal(restored.findCell('B6'), undefined);
  const reloaded = (await new Workbook().xlsx.load(await copy.xlsx.writeBuffer())).getWorksheet();
  assert.equal(reloaded.getCell('B2').value, 42);
  assert.equal(reloaded.getCell('B2').font.italic, true);
  assert.equal(reloaded.getTable('Sparse').rows[0][1], 42);
});

test('filling and deleting a sparse table slot count as edits even if the width stays fixed', () => {
  const sheet = new Workbook().addWorksheet('Data');
  const table = sheet.addTable({
    name: 'Sparse',
    ref: 'A1',
    columns: [{ name: 'Key' }, { name: 'Qty' }],
    rows: [['A', ,]],
  });
  const cell = sheet.getCell('B2');
  cell.value = 42;
  table.rows[0][1] = null;
  table.commit();
  assert.equal(cell.value, null);
  cell.value = 53;
  delete table.rows[0][1];
  table.commit();
  assert.equal(cell.value, 53);
  assert.equal(Object.hasOwn(sheet.model.tables[0].rows[0], 1), false);
  table.rows[0][1] = 7;
  assert.throws(() => sheet.spliceRows(1, 2), /pending table changes/);
  table.commit();
  assert.equal(cell.value, 7);
  assert.throws(() => table.addRow(['long', 1, 2]), RangeError);
});

test('short and empty rows preserve trailing cells, styles and draft lengths', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Items');
  for (const ref of ['B2', 'B3', 'B4']) {
    sheet.getCell(ref).value = 42;
    sheet.getCell(ref).font = { italic: true };
  }
  const table = sheet.addTable({
    name: 'Items',
    ref: 'A1',
    columns: [{ name: 'Key' }, { name: 'Qty', style: { font: { bold: true } } }],
    rows: [['first'], []],
  });
  table.addRow(['third']);
  table.commit();
  assert.equal(table.model.tableRef, 'A1:B4');
  const restored = new Workbook();
  restored.model = book.model;
  for (const tab of [sheet, restored.getWorksheet()]) {
    assert.deepEqual(tab.getTable('Items').rows, [['first'], [], ['third']]);
    for (const ref of ['B2', 'B3', 'B4']) {
      assert.equal(tab.getCell(ref).value, 42);
      assert.equal(tab.getCell(ref).font.italic, true);
      assert.equal(tab.getCell(ref).font.bold, undefined);
    }
  }
  const loaded = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(loaded.getWorksheet().getTable('Items').rows, [
    ['first', 42],
    [null, 42],
    ['third', 42],
  ]);
  table.rows[0].push(null);
  table.commit();
  assert.equal(sheet.getCell('B2').value, null);
  assert.equal(sheet.getCell('B2').font.bold, true);
  table.rows[1].push('changed', 1, 2);
  assert.throws(() => table.commit(), RangeError);
  assert.equal(sheet.findCell('A3')?.value ?? null, null);
  assert.equal(sheet.getCell('B3').value, 42);
});

test('inserting a column respects short row lengths and clears missing column entries', () => {
  const sheet = new Workbook().addWorksheet();
  const table = sheet.addTable({
    name: 'Items',
    ref: 'A1',
    columns: [{ name: 'Key' }, { name: 'Qty' }],
    rows: [
      ['one', 1],
      ['two', 2],
    ],
  });
  sheet.getCell('C3').value = 42;
  assert.throws(() => table.addColumn({ name: 'TooMany' }, [1, 2, 3]), RangeError);
  assert.equal(table.width, 2);
  table.addColumn({ name: 'Price' }, [4]);
  table.commit();
  assert.equal(sheet.getCell('C2').value, 4);
  assert.equal(sheet.getCell('C3').value, null);
  assert.equal(Object.hasOwn(table.rows[1], 2), true);
  table.addRow(['three']);
  table.addRow([]);
  table.addColumn({ name: 'Units' }, [7, 8, 9, 10], 2);
  table.commit();
  assert.deepEqual(table.rows, [['one', 1, 7, 4], ['two', 2, 8, null], ['three', 9], [10]]);
  assert.equal(sheet.getCell('B4').value, 9);
  assert.equal(sheet.getCell('A5').value, 10);
});

test('moving a sparse table clears stored cells without walking the full rectangle', (t) => {
  const sheet = new Workbook().addWorksheet();
  const table = sheet.addTable({
    name: 'Items',
    ref: 'A1',
    headerRow: false,
    columns: Array.from({ length: 256 }, (_, i) => ({ name: 'Field' + i })),
    rows: Array.from({ length: 128 }, () => []),
  });
  sheet.getCell('C1').value = 'old';
  sheet.getCell('C1').font = { italic: true };
  sheet.getCell('D2').value = 'overlap';
  sheet.getCell('A129').value = 'outside';
  const lookup = t.mock.method(Object.getPrototypeOf(sheet), 'findCell');
  table.ref = 'D2';
  table.commit();
  assert.ok(lookup.mock.callCount() < 128, 'Scanned the old rectangle');
  assert.equal(sheet.getCell('C1').value, null);
  assert.equal(sheet.getCell('C1').font.italic, true);
  assert.equal(sheet.getCell('D2').value, 'overlap');
  assert.equal(sheet.getCell('A129').value, 'outside');
  assert.equal(sheet.allocatedRows().length, 3);
});

test('a missing value in addColumn inserts an explicit blank into each affected row', () => {
  const sheet = new Workbook().addWorksheet('Data');
  const table = sheet.addTable({
    name: 'Sparse',
    ref: 'A1',
    columns: [{ name: 'Key' }],
    rows: [['A'], ['B']],
  });
  sheet.getCell('B2').value = 42;
  table.addColumn({ name: 'Qty' }, [, 5]);
  table.commit();
  assert.equal(sheet.getCell('B2').value, null);
  assert.equal(sheet.getCell('B3').value, 5);
  assert.equal(Object.hasOwn(table.rows[0], 1), true);
});

test('tables write headers, rows, filters, subtotal and custom formula cells on creation', () => {
  const sheet = new Workbook().addWorksheet(),
    data = sales(),
    table = sheet.addTable(data);
  assert.equal(table, sheet.getTable('Sales'));
  assert.equal(table.getColumn(1).name, 'Qty');
  assert.equal(table.getColumn(1).totalsRowFormula, 'SUBTOTAL(109,Sales[Qty])');
  assert.equal(sheet.getCell('B2').value, 'Item');
  assert.equal(sheet.getCell('C4').value, 8);
  assert.equal(sheet.getCell('B5').value, 'Total');
  assert.equal(sheet.getCell('C5').result, 12);
  assert.equal(sheet.getCell('D5').formula, 'SUM(D3:D4)');
  data.rows[0][1] = 900;
  assert.equal(table.rows[0][1], 4);
  sheet.removeTable('Sales');
  assert.deepEqual(sheet.getTables(), []);
  assert.equal(sheet.getCell('B2').value, 'Item');
  assert.throws(() => table.commit());
});
test('zero-based table changes, movement and resizing apply together at commit', () => {
  const s = new Workbook().addWorksheet(),
    t = s.addTable(sales());
  t.addRow(['new', 5, 2], 1);
  t.removeRows(0, 1);
  t.removeColumns(2, 1);
  t.addColumn({ name: 'Price', totalsRowFunction: 'average' }, [3, 7], 1);
  t.getColumn(2).name = 'Units';
  t.showColumnStripes = true;
  t.ref = 'F6';
  assert.equal(s.getCell('C4').value, 8);
  assert.equal(s.findCell('F6'), undefined);
  t.commit();
  assert.equal(s.getCell('C4').value, null);
  assert.deepEqual(s.getRow(6).values.slice(6), ['Item', 'Price', 'Units']);
  assert.deepEqual(s.getRow(7).values.slice(6), ['new', 3, 5]);
  assert.equal(s.getCell('G9').formula, 'SUBTOTAL(101,Sales[Price])');
  assert.equal(s.getCell('H9').formula, 'SUBTOTAL(109,Sales[Units])');
  t.headerRow = false;
  t.totalsRow = false;
  t.commit();
  assert.equal(s.getCell('F6').value, 'new');
  assert.equal(s.getCell('H9').value, null);
});
test('a workbook-wide table name and range conflict or invalid edit leaves the grid unchanged', () => {
  const w = new Workbook(),
    s = w.addWorksheet(),
    t = s.addTable(sales());
  assert.throws(() => w.addWorksheet().addTable({ ...sales(), name: 'sales' }));
  assert.throws(() => s.addTable({ ...sales(), name: 'Other', ref: 'C3' }));
  assert.throws(() => s.addTable({ ...sales(), name: 'Bad', ref: 'A20', rows: [[1, 2, NaN]] }));
  assert.equal(s.findCell('A20'), undefined);
  assert.throws(() => s.mergeCellsWithoutStyle('D5:E5'));
  assert.throws(() => s.spliceRows(3, 2), /every data row/);
  t.ref = 'XFD1048576';
  assert.throws(() => t.commit());
  assert.equal(s.getCell('B2').value, 'Item');
  assert.equal(s.getCell('C4').value, 8);
});
test('table parts use distinct identities, coexist with links, reload and remain editable', async () => {
  const w = new Workbook(),
    s = w.addWorksheet();
  s.addTable(sales());
  s.getCell('A1').value = { text: 'link', hyperlink: 'https://example.org' };
  w.addWorksheet().addTable({ ...sales(), name: 'More', headerRow: false, totalsRow: false });
  const bytes = await w.xlsx.writeBuffer(),
    parts = unzipSync(bytes);
  for (const id of [1, 2])
    assert.match(strFromU8(parts['xl/tables/table' + id + '.xml']), new RegExp('id="' + id + '"'));
  const copy = await new Workbook().xlsx.load(bytes);
  const table = copy.getWorksheet().getTable('Sales');
  assert.equal(table.ref, 'B2');
  assert.equal(table.getColumn(1).filterButton, true);
  assert.equal(table.showRowStripes, true);
  assert.equal(copy.getWorksheet().getCell('A1').hyperlink, 'https://example.org');
  assert.equal(copy.getWorksheet(2).getTable('More').headerRow, false);
  table.addRow(['z', 3, 4]);
  table.commit();
  const reopened = await new Workbook().xlsx.load(await copy.xlsx.writeBuffer());
  assert.equal(reopened.getWorksheet().getCell('B5').value, 'z');
  assert.equal(reopened.getWorksheet().getCell('C6').formula, 'SUBTOTAL(109,Sales[Qty])');
  const path = 'xl/tables/table1.xml';
  parts[path] = strToU8(strFromU8(parts[path]).replace('ref="B2:D5"', 'ref="B2:D1048576"'));
  await assert.rejects(w.xlsx.load(zipSync(parts), { limits: { maxTableCells: 250_000 } }), {
    code: 'LIMIT',
    limit: 'maxTableCells',
  });
  assert.equal(w.getWorksheet(), s);
});

test('table dimensions, column styling and edits stay separate from the last committed metadata', async () => {
  const book = new Workbook(),
    s = book.addWorksheet();
  const table = s.addTable(sales());
  assert.deepEqual(
    [table.width, table.height, table.filterHeight, table.tableHeight],
    [3, 2, 3, 4],
  );
  const field = table.getColumn(1);
  field.name = 'Shares';
  field.style = { font: { bold: true } };
  const prior = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(prior.getWorksheet().getTable('Sales').getColumn(1).name, 'Qty');
  table.commit();
  assert.equal(s.getCell('C4').font.bold, true);
  assert.equal(s.getCell('C5').formula, 'SUBTOTAL(109,Sales[Shares])');
  assert.throws(() => table.addRow(['excess', 2, 3, 4]), RangeError);
  assert.throws(() => table.removeColumns(0, 3));
  assert.equal(table.height, 2);
  // As with Array.splice, a negative position counts from the end.
  table.removeRows(-1, 1);
  assert.equal(table.height, 1);
});

test('table count and rectangular cell limits are aggregate across sheets', async () => {
  const book = new Workbook();
  book.addWorksheet().addTable(sales());
  book.addWorksheet().addTable({ ...sales(), name: 'West' });
  const bytes = await book.xlsx.writeBuffer();
  for (const [limit, n] of [
    ['maxTables', 2],
    ['maxTableCells', 24],
  ]) {
    await new Workbook().xlsx.load(bytes, { limits: { [limit]: n } });
    await assert.rejects(new Workbook().xlsx.load(bytes, { limits: { [limit]: n - 1 } }), {
      code: 'LIMIT',
      limit,
    });
  }
});

test('table model, explicit validation, load and store keep sheet edits behind commit', async () => {
  const book = new Workbook(),
    s = book.addWorksheet('Sales'),
    target = book.addWorksheet('Copy');
  const table = s.addTable(sales());
  assert.equal(table.model.tableRef, 'B2:D5');
  assert.equal(table.model.autoFilterRef, 'B2:D4');
  assert.equal(table.model.tl.$col$row, '$B$2');
  const units = table.getColumn(1);
  assert.equal(table.getFormula(units), 'SUBTOTAL(109,Sales[Qty])');
  assert.equal(table.getFormula({ name: 'x', totalsRowFunction: 'none' }), null);
  assert.equal(table.getFormula(table.getColumn(2)), 'SUM(D3:D4)');
  assert.throws(() => table.getFormula({ name: 'x', totalsRowFunction: 'invalid' }));
  table.cacheState();
  table.model.ref = 'E7';
  table.model.rows[0][1] = 10;
  table.validate();
  assert.equal(table.model.tableRef, 'E7:G10');
  assert.equal(s.findCell('E7'), undefined);
  table.load(target);
  assert.equal(target.getCell('F8').value, 10);
  assert.equal(target.getCell('F10').formula, 'SUBTOTAL(109,Sales[Qty])');
  assert.equal(target.getTables().length, 0);
  table.store();
  assert.equal(s.getCell('B2').value, null);
  assert.equal(s.getCell('F8').value, 10);
  units.name = 'Pieces';
  table.commit();
  assert.equal(s.getCell('F7').value, 'Pieces');
  assert.equal(s.getCell('F10').formula, 'SUBTOTAL(109,Sales[Pieces])');
  table.displayNamename = 'SalesDisplay';
  assert.equal(table.displayName, 'SalesDisplay');
  const before = structuredClone(table.model);
  assert.throws(() => {
    table.model = { ...before, ref: 'XFD1048576' };
  });
  assert.equal(table.ref, 'E7');
  table.model = { ...before, ref: 'A1' };
  table.commit();
  assert.equal(s.getCell('B2').value, 10);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(copy.getWorksheet().getTable('Sales').ref, 'A1');
});

test('table themes distinguish no theme from the default and drop unknown imported names', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet(),
    table = sheet.addTable(sales());
  for (const [draft, expected] of [
    ['TableStyleLight21', 'TableStyleLight21'],
    ['TableStyleMedium28', 'TableStyleMedium28'],
    ['TableStyleDark11', 'TableStyleDark11'],
    [null, null],
    [undefined, 'TableStyleMedium2'],
  ]) {
    table.theme = draft;
    table.commit();
    const loaded = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
    assert.equal(loaded.getWorksheet().getTable('Sales').theme, expected);
  }
  const parts = unzipSync(await book.xlsx.writeBuffer()),
    path = 'xl/tables/table1.xml';
  parts[path] = strToU8(strFromU8(parts[path]).replace('TableStyleMedium2', 'TableStyleMedium29'));
  const custom = (await new Workbook().xlsx.load(zipSync(parts))).getWorksheet().getTable('Sales');
  assert.equal(custom.theme, null);
  assert.equal(custom.ref, table.ref);
});

test('table column formatting applies only the specified fields at creation and commit', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Sales');
  sheet.getColumn('C').numFmt = '0.00';
  sheet.getCell('C3').alignment = { horizontal: 'right' };
  const view = sheet.getCell('C3').style;
  const options = sales();
  options.columns[1].style = { font: { italic: true } };
  const table = sheet.addTable(options);
  assert.equal(sheet.getCell('C3').numFmt, '0.00');
  assert.equal(view.font.italic, true);
  assert.equal(sheet.getCell('C3').style, view);
  table.getColumn(1).style = { font: { bold: true, name: 'Comic Sans MS' } };
  table.commit();
  table.commit();
  for (const n of [2, 3, 4, 5]) {
    const cell = sheet.getCell(n, 3);
    assert.equal(cell.numFmt, '0.00');
    assert.deepEqual(cell.font, { bold: true, name: 'Comic Sans MS' });
  }
  assert.equal(view.alignment.horizontal, 'right');
  assert.equal(view.font.bold, true);
  const copy = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  assert.equal(copy.getCell('C3').numFmt, '0.00');
  assert.equal(copy.getCell('C3').alignment.horizontal, 'right');
  assert.equal(copy.getCell('C5').font.name, 'Comic Sans MS');
});

test('table moves use destination styles and a rejected edit cannot clear the original grid', () => {
  const sheet = new Workbook().addWorksheet();
  const table = sheet.addTable(sales());
  const target = sheet.getCell('G7');
  target.value = 'prior';
  target.style = { numFmt: '0%', protection: { locked: false }, font: { italic: true } };
  table.ref = 'F6';
  const field = table.getColumn(1);
  field.style = { font: { size: -3 } };
  assert.throws(() => table.commit(), RangeError);
  assert.equal(sheet.getCell('C3').value, 4);
  assert.equal(target.value, 'prior');
  field.style = { font: undefined, alignment: { horizontal: 'center' } };
  table.commit();
  assert.equal(target.value, 4);
  assert.equal(target.font, undefined);
  assert.equal(target.numFmt, '0%');
  assert.equal(target.protection.locked, false);
  assert.equal(target.alignment.horizontal, 'center');
  assert.equal(sheet.getCell('C3').value, null);
});

test('table styles never write unrelated cell properties', () => {
  const sheet = new Workbook().addWorksheet();
  const options = sales();
  options.columns[1].style = {
    value: 123,
    note: 'unexpected',
    name: 'Unexpected',
    font: { bold: true },
  };
  const table = sheet.addTable(options);
  table.commit();
  const cell = sheet.getCell('C3');
  assert.equal(cell.value, 4);
  assert.equal(cell.font.bold, true);
  assert.equal(cell.note, undefined);
  assert.deepEqual(cell.names, []);
});

test('unchanged table commits preserve worksheet edits before and after XLSX load', async () => {
  const book = new Workbook();
  book.addWorksheet().addTable(sales());
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  for (const source of [book, copy]) {
    const sheet = source.getWorksheet(),
      table = sheet.getTable('Sales');
    const total = { formula: 'C3*2', result: 84 };
    sheet.getCell('C3').value = 42;
    sheet.getCell('C5').value = total;
    sheet.getCell('B2').value = 'Edited header';
    table.commit();
    table.commit();
    assert.equal(sheet.getCell('C3').value, 42);
    assert.equal(sheet.getCell('B2').value, 'Edited header');
    assert.deepEqual(sheet.getCell('C5').value, total);
    const saved = (await new Workbook().xlsx.load(await source.xlsx.writeBuffer())).getWorksheet();
    assert.equal(saved.getCell('C3').value, 42);
    assert.deepEqual(saved.getCell('C5').value, total);
  }
});

test('explicit store and cacheState still apply a table even without draft edits', () => {
  const sheet = new Workbook().addWorksheet(),
    table = sheet.addTable(sales());
  sheet.getCell('C3').value = 42;
  table.store();
  assert.equal(sheet.getCell('C3').value, 4);
  sheet.getCell('C3').value = 43;
  table.cacheState();
  table.commit();
  assert.equal(sheet.getCell('C3').value, 4);
  sheet.getCell('C3').value = 44;
  table.commit();
  assert.equal(sheet.getCell('C3').value, 44);
});

test('table commit detects nested draft edits and mutable dates without losing rollback', () => {
  const sheet = new Workbook().addWorksheet();
  const options = sales();
  const date = new Date('2022-01-01T00:00:00Z');
  options.rows[0] = [date, 4, { formula: 'B3', result: date }];
  options.columns[2].totalsRowResult = date;
  const table = sheet.addTable(options);
  table.rows[0][0].setUTCFullYear(2023);
  table.commit();
  assert.equal(sheet.getCell('B3').value.getUTCFullYear(), 2023);
  table.model.rows[0][2].result.setUTCFullYear(2024);
  table.commit();
  assert.equal(sheet.getCell('D3').result.getUTCFullYear(), 2024);
  table.getColumn(2).totalsRowResult.setUTCFullYear(2025);
  table.commit();
  assert.equal(sheet.getCell('D5').result.getUTCFullYear(), 2025);
  const iso = table.rows[0][0].toISOString();
  table.rows[0][0] = iso;
  table.commit();
  assert.equal(sheet.getCell('B3').value, iso);
  table.model.rows[0][1] = 17;
  table.validate();
  table.commit();
  assert.equal(sheet.getCell('C3').value, 17);
  sheet.getCell('C3').value = 99;
  table.rows[0][1] = NaN;
  assert.throws(() => table.commit());
  table.rows[0][1] = 17;
  table.commit();
  assert.equal(sheet.getCell('C3').value, 99);
});

test('an explicit none on the first column defaults to Total and respects a supplied label', () => {
  for (const label of [undefined, 'Summary', '']) {
    const options = totalsTable();
    if (label !== undefined) options.columns[0].totalsRowLabel = label;
    const sheet = new Workbook().addWorksheet();
    const table = sheet.addTable(options);
    assert.equal(table.getColumn(0).totalsRowLabel, label ?? 'Total');
    assert.equal(sheet.getCell('A5').value, label ?? 'Total');
    assert.equal(table.getFormula(table.getColumn(0)), null);
    assert.equal(sheet.getCell('B5').value, null);
    assert.equal(table.getFormula(table.getColumn(1)), null);
  }
});

test('all built-in and custom table formulas follow column renames and retain supplied caches', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Checks');
  const table = sheet.addTable(totalsTable());
  const expected = [
    '101,Stats[Mean]',
    '102,Stats[Numbers]',
    '103,Stats[Count]',
    '104,Stats[High]',
    '105,Stats[Low]',
    '107,Stats[Deviation]',
    '110,Stats[Variance]',
    '109,Stats[Net]',
  ].map((item) => 'SUBTOTAL(' + item + ')');
  expected.push('SUM(J2:J4)>0');
  const results = [0, 3, 3, 2, -2, 2, 4, 0, false];
  const check = (ws) => {
    const totals = ws.getTable('Stats');
    for (const [i, formula] of expected.entries()) {
      const column = totals.getColumn(i + 2);
      assert.equal(totals.getFormula(column), formula);
      assert.equal(column.totalsRowFormula, formula);
      assert.equal(column.totalsRowResult, results[i]);
      const cell = ws.getCell(5, i + 3);
      assert.equal(cell.formula, formula);
      assert.equal(cell.result, results[i]);
    }
  };
  check(sheet);
  table.getColumn(7).name = 'Sample spread';
  table.getColumn(8).name = 'Sample variance';
  table.commit();
  expected[5] = 'SUBTOTAL(107,Stats[Sample spread])';
  expected[6] = 'SUBTOTAL(110,Stats[Sample variance])';
  check(sheet);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  check(copy.getWorksheet());
});

test('an unchanged imported table leaves legacy totals intact until the next draft edit', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Checks');
  sheet.addTable(totalsTable());
  sheet.getCell('H5').value = { formula: 'SUBTOTAL(106,Stats[Deviation])', result: 2 };
  sheet.getCell('I5').value = { formula: 'SUBTOTAL(107,Stats[Variance])', result: 4 };
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const target = copy.getWorksheet();
  const table = target.getTable('Stats');
  table.commit();
  assert.equal(target.getCell('H5').formula, 'SUBTOTAL(106,Stats[Deviation])');
  assert.equal(target.getCell('I5').formula, 'SUBTOTAL(107,Stats[Variance])');
  table.getColumn(7).name = 'Spread';
  table.commit();
  assert.equal(target.getCell('H5').formula, 'SUBTOTAL(107,Stats[Spread])');
  assert.equal(target.getCell('I5').formula, 'SUBTOTAL(110,Stats[Variance])');
});

test('the worksheet table registry follows registration keys through rename, reload and removal', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Report');
  const registry = sheet.tables;
  const table = sheet.addTable(sales());
  assert.deepEqual(Object.keys(registry), ['Sales']);
  assert.equal(registry.Sales, table);
  assert.equal(table.table, table.model);
  table.name = 'Revised';
  table.commit();
  assert.equal(table.displayName, 'Revised');
  assert.equal(sheet.getTable('Sales'), table);
  assert.equal(sheet.getTable('Revised'), undefined);
  assert.equal(registry.Sales, table);
  assert.throws(() => sheet.addTable({ ...sales(), ref: 'G1' }), /Duplicate table/);
  assert.equal(sheet.findCell('G1'), undefined);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const loaded = copy.getWorksheet();
  assert.deepEqual(Object.keys(loaded.tables), ['Revised']);
  assert.equal(loaded.tables.Revised, loaded.getTable('Revised'));
  assert.equal(loaded.tables.Revised.table.name, 'Revised');
  sheet.removeTable('Sales');
  assert.deepEqual(Object.keys(registry), []);
  assert.throws(() => table.commit(), /Detached/);
});

test('table column handles follow draft fields across insertion and detach on model replacement', () => {
  const sheet = new Workbook().addWorksheet();
  const table = sheet.addTable(sales());
  const units = table.getColumn(1);
  assert.notEqual(units, table.getColumn(1));
  assert.equal(units.table, table);
  assert.equal(units.column, table.model.columns[1]);
  assert.equal(units.index, 1);
  table.addColumn({ name: 'New' }, [3, 4], 0);
  assert.equal(units.column, table.columns[2]);
  assert.equal(units.index, 1);
  assert.equal(table.getColumn(2).index, 2);
  units.column.name = 'Count';
  assert.equal(units.name, 'Count');
  units.name = 'Units';
  units.filterButton = false;
  units.totalsRowResult = 99;
  units.style = { font: { bold: true } };
  table.commit();
  assert.equal(sheet.getCell('D2').value, 'Units');
  assert.equal(sheet.getCell('D3').font.bold, true);
  assert.equal(sheet.getCell('D5').result, 99);
  assert.equal(units.column.filterButton, false);
  assert.equal(units.column, table.table.columns[2]);
  const before = table.table;
  assert.throws(() => {
    table.table = { ...before, ref: 'XFD1048576' };
  }, RangeError);
  assert.equal(table.table, before);
  table.table = structuredClone(before);
  assert.notEqual(table.table, before);
  units.name = 'Old';
  assert.equal(table.getColumn(2).name, 'Units');
});

test('registry keys cannot alter the prototype or bypass table validation', () => {
  const sheet = new Workbook().addWorksheet();
  const registry = sheet.tables;
  assert.equal(registry.constructor, undefined);
  assert.equal(sheet.getTable('__proto__'), undefined);
  for (const [name, ref] of [
    ['__proto__', 'A1'],
    ['constructor', 'E1'],
    ['toString', 'I1'],
  ]) {
    const table = sheet.addTable({ ...sales(), name, ref });
    assert.equal(registry[name], table);
    assert.equal(sheet.getTable(name), table);
    assert.throws(() => {
      delete registry[name];
    }, TypeError);
    assert.throws(() => {
      registry[name] = undefined;
    }, TypeError);
  }
  assert.throws(() => Object.defineProperty(registry, 'Invalid', { value: 42 }), TypeError);
  assert.throws(() => Object.setPrototypeOf(registry, {}), TypeError);
  assert.throws(() => Object.preventExtensions(registry), TypeError);
  assert.deepEqual(Object.keys(registry), ['__proto__', 'constructor', 'toString']);
  const previous = sheet.getTable('constructor');
  sheet.model = sheet.model;
  assert.notEqual(sheet.getTable('constructor'), previous);
  assert.equal(sheet.tables.constructor, sheet.getTable('constructor'));
});

function loadedOrders(tableRef = 'B2:D5') {
  return {
    name: 'Orders',
    displayName: 'Orders',
    tableRef,
    headerRow: true,
    totalsRow: true,
    columns: [
      { name: 'Item', totalsRowLabel: 'Total' },
      { name: 'Qty', totalsRowFunction: 'sum', filterButton: true },
      { name: 'Tax', totalsRowFunction: 'custom' },
    ],
    style: { theme: 'TableStyleDark3', showRowStripes: true },
  };
}

test('loaded table records recover grid rows, formulas and cached totals before edits', async () => {
  for (const standalone of [true, false]) {
    const source = new Workbook();
    const sheet = source.addWorksheet('Data');
    sheet.addTable(sales());
    sheet.getCell('C3').value = 19;
    sheet.getCell('C3').font = { italic: true };
    sheet.getCell('D5').value = { formula: 'SUM(D3:D4)', result: 0 };
    const model = source.model;
    const input = loadedOrders();
    model.worksheets[0].tables = [input];
    const copy = new Workbook();
    if (standalone) copy.addWorksheet('Data').model = model.worksheets[0];
    else copy.model = model;
    const tab = copy.getWorksheet('Data'),
      table = tab.getTable('Orders');
    assert.equal(table.ref, 'B2');
    assert.deepEqual(table.rows, [
      ['x', 19, 2],
      ['y', 8, 3],
    ]);
    assert.equal(table.getColumn(1).totalsRowResult, 12);
    assert.equal(table.getColumn(2).totalsRowResult, 0);
    assert.equal(table.getColumn(2).totalsRowFormula, 'SUM(D3:D4)');
    assert.equal(input.columns[2].totalsRowFormula, undefined);
    assert.equal(table.getColumn(1).filterButton, true);
    assert.equal(table.showRowStripes, true);
    assert.equal(tab.getCell('C3').font.italic, true);
    table.addRow(['Ink', 4, 5]);
    table.commit();
    const saved = await new Workbook().xlsx.load(await copy.xlsx.writeBuffer());
    const result = saved.getWorksheet('Data');
    assert.equal(result.getTable('Orders').model.tableRef, 'B2:D6');
    assert.equal(result.getCell('D6').formula, 'SUM(D3:D4)');
    assert.equal(result.getCell('C5').value, 4);
    assert.equal(result.getCell('C3').value, 19);
    assert.equal(sheet.getCell('C5').result, 12);
  }
});

test('headerless loaded tables recover sparse rows and ExcelJS differential formats', () => {
  const book = new Workbook(),
    sheet = book.addWorksheet();
  sheet.getCell('C3').value = 'Pen';
  sheet.getCell('D5').value = 8;
  const model = sheet.model;
  const style = {
    alignment: null,
    border: null,
    fill: null,
    font: { bold: true },
    numFmt: { id: 2, formatCode: '0.00' },
    protection: null,
  };
  model.tables = [
    {
      name: 'Orders',
      tableRef: 'C3:D5',
      headerRow: false,
      totalsRow: false,
      columns: [{ name: 'Item' }, { name: 'Qty', style }],
    },
  ];
  sheet.model = model;
  const table = sheet.getTable('Orders');
  assert.deepEqual(table.rows, [
    ['Pen', null],
    [null, null],
    [null, 8],
  ]);
  assert.deepEqual(table.getColumn(1).style, { font: { bold: true }, numFmt: '0.00' });
  assert.equal(sheet.getCell('D5').numFmt, undefined);
  sheet.getCell('D6').alignment = { horizontal: 'right' };
  table.addRow(['New', 9]);
  table.commit();
  assert.equal(sheet.getCell('D6').numFmt, '0.00');
  assert.equal(sheet.getCell('D6').alignment.horizontal, 'right');
  assert.equal(sheet.getCell('D6').font.bold, true);
});

test('a disabled custom total with no saved formula stays dormant until the formula is supplied', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet();
  sheet.addRow(['Item', 'Qty']);
  sheet.addRow(['Pen', 5]);
  const model = sheet.model;
  model.tables = [
    {
      name: 'Orders',
      tableRef: 'A1:B2',
      headerRow: true,
      totalsRow: false,
      columns: [{ name: 'Item' }, { name: 'Qty', totalsRowFunction: 'custom' }],
    },
  ];
  sheet.model = model;
  const table = sheet.getTable('Orders');
  table.addRow(['Cup', 7]);
  table.commit();
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const restored = copy.getWorksheet().getTable('Orders');
  assert.equal(restored.getColumn(1).totalsRowFunction, 'custom');
  restored.totalsRow = true;
  assert.throws(() => restored.commit(), /formula/);
  assert.equal(copy.getWorksheet().getCell('B4').value, null);
  restored.getColumn(1).totalsRowFormula = 'SUM(B2:B3)';
  restored.commit();
  assert.equal(copy.getWorksheet().getCell('B4').formula, 'SUM(B2:B3)');
});

test('invalid or over-budget loaded tables cannot replace an existing workbook', () => {
  const book = new Workbook(),
    held = book.addWorksheet('Held');
  const source = new Workbook();
  source.addWorksheet('First');
  source.addWorksheet('Last');
  for (const ref of ['B2:D2', 'B2:C5', 'D5:B2', 'One!B2:D5']) {
    const model = source.model;
    model.worksheets[1].tables = [loadedOrders(ref)];
    assert.throws(() => {
      book.model = model;
    });
    assert.equal(book.getWorksheet(), held);
  }
  // One table over the limit, then two that exceed it together.
  for (const refs of [['A1:E1048576'], ['A1:C1048576', 'A1:B1048576']]) {
    const model = source.model;
    for (const [i, tableRef] of refs.entries())
      model.worksheets[i].tables = [
        {
          name: 'Orders' + i,
          tableRef,
          headerRow: true,
          totalsRow: false,
          columns: ['Item', 'Qty', 'Price', 'Cost', 'Total']
            .slice(0, 'ABCDE'.indexOf(tableRef[3]) + 1)
            .map((name) => ({ name })),
        },
      ];
    assert.throws(() => {
      book.model = model;
    }, /table cell limit/i);
    assert.equal(book.getWorksheet(), held);
  }
  const partial = source.model;
  partial.worksheets[0].tables = [{ ...loadedOrders(), ref: 'B2' }];
  assert.throws(() => {
    book.model = partial;
  });
  assert.equal(book.getWorksheet(), held);
});

function linkedTable(sheet, name, style, patch, ref = 'A1') {
  return sheet.addTable({
    name,
    ref,
    style,
    columns: [
      { name: 'Item', style: patch },
      { name: 'Qty', style: patch },
    ],
    rows: [
      ['Pen', 1],
      ['Box', 2],
    ],
  });
}

test('table models link appearance and column patches to cells and other tables inside a copy', async () => {
  for (const standalone of [false, true]) {
    const book = new Workbook();
    const first = book.addWorksheet('First');
    const second = standalone ? first : book.addWorksheet('Second');
    const style = { theme: 'TableStyleMedium2', showRowStripes: true };
    const patch = {
      font: { bold: true, color: { argb: 'FF102030' } },
      alignment: { horizontal: 'left' },
    };
    first.getCell('D1').font = patch.font;
    first.getCell('D1').value = 'Outside';
    linkedTable(first, 'ItemsOne', style, patch);
    linkedTable(second, 'ItemsTwo', style, patch, 'F1');
    linkedTable(second, 'Independent', { ...style }, structuredClone(patch), 'I1');
    const model = standalone ? first.model : book.model;
    const sheets = standalone ? [model] : model.worksheets;
    const [left, right, independent] = sheets.flatMap((s) => s.tables);
    assert.equal(left.style, right.style);
    assert.notEqual(left.style, style);
    assert.notEqual(left.style, independent.style);
    assert.equal(left.columns[0].style, right.columns[1].style);
    assert.notEqual(left.columns[0].style, independent.columns[0].style);
    assert.equal(left.columns[0].style.font, sheets[0].rows[0].cells[0].style.font);
    const copy = new Workbook();
    if (standalone) copy.addWorksheet('First').model = model;
    else copy.model = model;
    const a = copy.getWorksheet('First'),
      b = standalone ? a : copy.getWorksheet('Second');
    const one = a.getTable('ItemsOne'),
      two = b.getTable('ItemsTwo');
    const field = one.getColumn(0).style;
    assert.equal(field, two.getColumn(1).style);
    assert.equal(one.model.style, two.model.style);
    one.showRowStripes = false;
    field.font.color.argb = 'FF778899';
    b.getCell('F2').alignment.indent = 2;
    assert.equal(field.alignment.indent, 2);
    assert.equal(two.showRowStripes, false);
    assert.equal(b.getTable('Independent').showRowStripes, true);
    assert.equal(b.getCell('I2').font.color.argb, 'FF102030');
    assert.equal(a.getCell('D1').font, field.font);
    assert.equal(a.getCell('B3').font, field.font);
    assert.equal(b.getCell('G1').font, field.font);
    assert.equal(left.style.showRowStripes, true);
    assert.equal(left.columns[0].style.font.color.argb, 'FF102030');
    assert.equal(style.showRowStripes, true);
    assert.equal(patch.font.color.argb, 'FF102030');
    two.addRow(['Ink', 3]);
    two.commit();
    assert.equal(b.getCell('F4').font, field.font);
    const saved = await new Workbook().xlsx.load(await copy.xlsx.writeBuffer());
    const loaded = saved.getWorksheet(b.name);
    assert.equal(loaded.getCell('G4').font.color.argb, 'FF778899');
    assert.equal(loaded.getTable('ItemsTwo').showRowStripes, false);
  }
});

test('model capture keeps the committed layout while copying live patch replacements and explicit clears', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const patch = { font: { bold: true }, numFmt: '0.00' };
  const table = linkedTable(sheet, 'Items', {}, patch);
  const replacement = { font: { italic: true }, alignment: undefined };
  Object.defineProperty(replacement, 'numFmt', {
    get() {
      throw new Error('non-enumerable format');
    },
  });
  table.getColumn(0).style = replacement;
  sheet.getCell('D1').font = replacement.font;
  sheet.getCell('D1').value = 1;
  table.addRow(['Ink', 3]);
  table.addColumn({ name: 'Extra' }, [1, 2, 3]);
  table.ref = 'K10';
  const copy = new Workbook();
  copy.model = book.model;
  const tab = copy.getWorksheet(),
    restored = tab.getTable('Items');
  assert.equal(restored.ref, 'A1');
  assert.equal(restored.width, 2);
  assert.equal(restored.height, 2);
  assert.equal(tab.getCell('A2').font.bold, true);
  const field = restored.getColumn(0);
  assert.equal(field.style.font, tab.getCell('D1').font);
  assert.equal(Object.hasOwn(field.style, 'alignment'), true);
  assert.equal(Object.hasOwn(field.style, 'numFmt'), false);
  tab.getCell('A4').alignment = { horizontal: 'right' };
  tab.getCell('A4').numFmt = '0%';
  restored.addRow(['More', 4]);
  restored.commit();
  assert.equal(tab.getCell('A4').alignment, undefined);
  assert.equal(tab.getCell('A4').numFmt, '0%');
  assert.equal(tab.getCell('A4').font, field.style.font);
});

test('table patches and full cell styles share only the fields they both read', () => {
  const sheet = new Workbook().addWorksheet();
  const common = { font: { bold: true } };
  const partial = Object.defineProperty({ ...common }, 'numFmt', { value: '0%' });
  linkedTable(sheet, 'Items', {}, partial);
  sheet.getCell('D1').style = partial;
  sheet.getCell('D1').value = 1;
  sheet.getCell('E1').style = common;
  sheet.getCell('E1').value = 2;
  sheet.getTable('Items').getColumn(1).style = common;
  const copy = new Workbook().addWorksheet();
  copy.model = sheet.model;
  const items = copy.getTable('Items');
  assert.equal(copy.getCell('D1').numFmt, '0%');
  assert.equal(items.getColumn(0).style.numFmt, undefined);
  assert.equal(items.getColumn(0).style.font, copy.getCell('D1').font);
  assert.equal(items.getColumn(1).style, copy.getCell('E1').style);
});

test('a cell style used as a table patch keeps its live view after model transfer', () => {
  const source = new Workbook().addWorksheet();
  const outside = source.getCell('F5');
  outside.value = 'Outside';
  outside.font = { bold: true };
  linkedTable(source, 'Items', {}, outside.style);
  const copy = new Workbook().addWorksheet();
  copy.model = source.model;
  const field = copy.getTable('Items').getColumn(0);
  assert.equal(field.style, copy.getCell('F5').style);
  field.style.numFmt = '0%';
  assert.equal(copy.getCell('F5').numFmt, '0%');
  assert.equal(outside.numFmt, undefined);
});

test('shared table settings read getters once per model and an invalid later table rolls back', () => {
  const book = new Workbook();
  const reads = [];
  const style = {
    get showRowStripes() {
      reads.push('stripes');
      return true;
    },
  };
  const font = {
    get bold() {
      reads.push('bold');
      return true;
    },
  };
  const patch = {
    get font() {
      reads.push('font');
      return font;
    },
  };
  for (const name of ['One', 'Two'])
    linkedTable(book.addWorksheet(name), 'Items' + name, style, patch);
  const target = new Workbook(),
    held = target.addWorksheet('Held');
  for (const key of ['appearance', 'font']) {
    reads.length = 0;
    const snapshot = book.model;
    assert.deepEqual(reads.sort(), ['bold', 'font', 'stripes']);
    const last = snapshot.worksheets[1].tables[0];
    if (key === 'appearance') last.style = { theme: 5 };
    else last.columns[1].style = { font: { size: -1 } };
    assert.throws(() => (target.model = snapshot));
    assert.equal(target.getWorksheet(), held);
  }
});

test('table column styles share nested edits across existing cells and newly committed rows', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const options = sales();
  const style = { font: { color: { argb: 'FF001122' } }, alignment: { indent: 1 } };
  options.columns[1].style = style;
  const before = sheet.getCell('C3').style;
  const table = sheet.addTable(options);
  const field = table.getColumn(1);
  assert.equal(field.style, style);
  assert.equal(before.font, style.font);
  field.style.font.bold = true;
  sheet.getCell('C5').font.color.argb = 'FFCC0033';
  assert.equal(sheet.getCell('C2').font.bold, true);
  assert.equal(before.font.color.argb, 'FFCC0033');
  table.addRow(['z', 5, 1]);
  table.commit();
  assert.equal(field.style, style);
  for (const n of [2, 3, 4, 5, 6]) {
    assert.equal(sheet.getCell(n, 3).font, style.font);
    assert.equal(sheet.getCell(n, 3).alignment, style.alignment);
  }
  sheet.getCell('C3').value = 88;
  style.alignment.indent = 3;
  table.commit();
  assert.equal(sheet.getCell('C3').value, 88);
  const copy = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  assert.equal(copy.getCell('C3').value, 88);
  assert.equal(copy.getCell('C6').font.color.argb, 'FFCC0033');
  assert.equal(copy.getCell('C5').alignment.indent, 3);
});

test('table style validation precedes grid updates and keeps the previous committed metadata', () => {
  const sheet = new Workbook().addWorksheet();
  const options = sales();
  const style = { font: { size: 12 } };
  options.columns[1].style = style;
  const table = sheet.addTable(options);
  const field = table.getColumn(1);
  field.style.font.size = -1;
  table.ref = 'H1';
  assert.throws(() => table.commit(), RangeError);
  assert.equal(sheet.getCell('C3').value, 4);
  assert.equal(sheet.findCell('I2'), undefined);
  assert.equal(table.metadata.columns[1].style.font.size, 12);
  style.font.size = 14;
  table.commit();
  assert.equal(sheet.getCell('I2').font, style.font);
  assert.equal(sheet.getCell('I2').font.size, 14);
  const replacement = { size: 14 };
  field.style.font = replacement;
  table.commit();
  assert.equal(sheet.getCell('I2').font, replacement);
  style.font.size = 15;
  assert.equal(sheet.getCell('I2').font.size, 15);
});

test('table column style input is validated once per write, including explicit clears', () => {
  const sheet = new Workbook().addWorksheet();
  const options = sales();
  let reads = 0;
  const font = {
    get bold() {
      reads++;
      return true;
    },
  };
  options.columns[1].style = { font, alignment: undefined };
  sheet.getCell('C3').alignment = { horizontal: 'right' };
  sheet.getCell('C4').style = { alignment: { horizontal: 'left' }, numFmt: '0.00' };
  const table = sheet.addTable(options);
  assert.equal(reads, 1);
  assert.equal(sheet.getCell('C3').alignment, undefined);
  assert.equal(sheet.getCell('C4').alignment, undefined);
  assert.equal(sheet.getCell('C4').numFmt, '0.00');
  assert.equal(sheet.getCell('C4').font, font);
  table.addRow(['z', 3, 4]);
  table.commit();
  assert.equal(reads, 2);
  assert.equal(sheet.getCell('C6').font, font);
});

test('omitted table filter buttons stay absent in drafts and read as hidden after export', async () => {
  const book = new Workbook();
  const options = sales();
  options.columns[2].filterButton = false;
  const table = book.addWorksheet().addTable(options);
  const flags = (t) => t.columns.map((_, i) => t.getColumn(i).filterButton);
  assert.deepEqual(flags(table), [undefined, true, false]);
  table.getColumn(0).name = 'Product';
  table.commit();
  assert.deepEqual(flags(table), [undefined, true, false]);
  table.getColumn(2).filterButton = 'yes';
  assert.throws(() => table.commit(), RangeError);
  table.getColumn(2).filterButton = false;
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(flags(copy.getWorksheet().getTable('Sales')), [false, true, false]);
});

test('column patches detach replaced components from imported styles and keep untouched links', async () => {
  const seed = new Workbook();
  const original = seed.addWorksheet();
  for (const [addr, numFmt] of [
    ['C3', '0.00'],
    ['G3', '0%'],
  ]) {
    const cell = original.getCell(addr);
    cell.value = 42;
    cell.style = {
      numFmt,
      font: { italic: true },
      border: { left: { style: 'thin' } },
    };
  }
  const book = await new Workbook().xlsx.load(await seed.xlsx.writeBuffer());
  const sheet = book.getWorksheet();
  const target = sheet.getCell('C3');
  const other = sheet.getCell('G3');
  assert.equal(target.font, other.font);
  const view = target.style;
  const options = sales();
  const font = { bold: true };
  options.columns[1].style = { font };
  sheet.addTable(options);
  assert.equal(view.font, font);
  assert.equal(other.font.italic, true);
  assert.equal(other.font.bold, undefined);
  assert.equal(view.border, other.border);
  assert.equal(view.numFmt, '0.00');
  assert.equal(other.numFmt, '0%');
  other.border.left.style = 'thick';
  assert.equal(view.border.left.style, 'thick');
});

test('table result caches survive inactive functions and appear only in active totals cells', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const table = sheet.addTable({
    name: 'Sales',
    ref: 'A1',
    columns: [
      { name: 'Item' },
      { name: 'Qty', totalsRowResult: 0 },
      { name: 'Price', totalsRowFunction: 'none', totalsRowResult: 12 },
    ],
    rows: [['pen', 0, 12]],
  });
  const qty = table.getColumn(1),
    price = table.getColumn(2);
  assert.equal(qty.totalsRowResult, 0);
  assert.equal(price.totalsRowResult, 12);
  table.validate();
  table.totalsRow = true;
  table.commit();
  assert.equal(sheet.getCell('B3').value, null);
  assert.equal(sheet.getCell('C3').value, null);
  const inactive = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(inactive.getWorksheet().getTable('Sales').getColumn(2).totalsRowResult, undefined);
  qty.totalsRowFunction = 'sum';
  price.totalsRowFunction = 'max';
  table.commit();
  assert.equal(sheet.getCell('B3').result, 0);
  assert.equal(sheet.getCell('C3').result, 12);
  price.totalsRowFunction = 'none';
  table.commit();
  assert.equal(price.totalsRowResult, 12);
  assert.equal(sheet.getCell('C3').value, null);
  price.totalsRowFunction = 'min';
  table.commit();
  table.commit();
  const saved = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(saved.getWorksheet().getCell('B3').result, 0);
  assert.equal(saved.getWorksheet().getCell('C3').result, 12);
  assert.equal(saved.getWorksheet().getCell('C3').formula, 'SUBTOTAL(105,Sales[Price])');
});

test('inactive table caches validate before the new table or draft changes reach the sheet', () => {
  const sheet = new Workbook().addWorksheet('Data');
  for (const bad of [Infinity, new Date(NaN), { error: 'bad' }, { formula: 'A1' }]) {
    assert.throws(() =>
      sheet.addTable({
        ...sales(),
        columns: [{ name: 'Item' }, { name: 'Qty', totalsRowResult: bad }, { name: 'Tax' }],
      }),
    );
    assert.equal(sheet.rowCount, 0);
    assert.equal(sheet.getTable('Sales'), undefined);
  }
  const table = sheet.addTable(sales());
  const qty = table.getColumn(1);
  qty.totalsRowFunction = 'none';
  qty.totalsRowResult = Infinity;
  table.ref = 'E3';
  assert.throws(() => table.commit());
  assert.equal(sheet.getCell('C5').result, 12);
  assert.equal(sheet.findCell('E3'), undefined);
  qty.totalsRowResult = false;
  table.commit();
  assert.equal(qty.totalsRowResult, false);
  qty.totalsRowFunction = 'custom';
  qty.totalsRowFormula = '1=0';
  table.commit();
  assert.equal(sheet.getCell('F6').result, false);
});

test('editing worksheet dates leaves the table draft and committed comparison independent', () => {
  const sheet = new Workbook().addWorksheet();
  const date = new Date(Date.UTC(2020, 0, 2));
  const table = sheet.addTable({
    name: 'Dates',
    ref: 'A1',
    columns: [{ name: 'Start' }, { name: 'End' }],
    rows: [[date, { formula: 'A2', result: date }]],
  });
  sheet.getCell('A2').value.setUTCFullYear(2025);
  sheet.getCell('B2').result.setUTCFullYear(2026);
  assert.equal(table.rows[0][0].getUTCFullYear(), 2020);
  assert.equal(table.rows[0][1].result.getUTCFullYear(), 2020);
  table.commit();
  assert.equal(sheet.getCell('A2').value.getUTCFullYear(), 2025);
  assert.equal(sheet.getCell('B2').result.getUTCFullYear(), 2026);
});

test('table cache dates and errors detach from inputs and update cells only on commit', () => {
  const when = new Date('2026-02-03T00:00:00Z'),
    error = { error: '#N/A' };
  const sheet = new Workbook().addWorksheet('Data');
  const table = sheet.addTable({
    ...sales(),
    columns: [
      { name: 'Item' },
      { name: 'When', totalsRowResult: when },
      { name: 'Tax', totalsRowResult: error },
    ],
  });
  const dateColumn = table.getColumn(1),
    errorColumn = table.getColumn(2);
  when.setUTCFullYear(2020);
  error.error = '#NUM!';
  assert.equal(dateColumn.totalsRowResult.getUTCFullYear(), 2026);
  assert.equal(errorColumn.totalsRowResult.error, '#N/A');
  dateColumn.totalsRowFunction = 'max';
  errorColumn.totalsRowFunction = 'sum';
  table.commit();
  dateColumn.totalsRowResult.setUTCFullYear(2027);
  errorColumn.totalsRowResult.error = '#DIV/0!';
  assert.equal(sheet.getCell('C5').result.getUTCFullYear(), 2026);
  assert.equal(sheet.getCell('D5').result.error, '#N/A');
  table.commit();
  assert.equal(sheet.getCell('C5').result.getUTCFullYear(), 2027);
  assert.equal(sheet.getCell('D5').result.error, '#DIV/0!');
});

test('committing table appearance preserves worksheet edits on fresh and imported tables', async () => {
  const book = new Workbook();
  const data = sales();
  data.columns[1].style = { font: { bold: true } };
  book.addWorksheet().addTable(data);
  const loaded = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  for (const source of [book, loaded]) {
    const sheet = source.getWorksheet();
    const table = sheet.getTable('Sales');
    const cell = sheet.getCell('C3');
    cell.value = 42;
    const editedFont = { italic: true };
    cell.font = editedFont;
    sheet.getCell('B2').value = 'Edited header';
    sheet.getCell('C5').value = { formula: 'C3*2', result: 84 };
    for (const key of [
      'showFirstColumn',
      'showLastColumn',
      'showRowStripes',
      'showColumnStripes',
    ]) {
      table[key] = !table[key];
      table.commit();
      assert.equal(cell.value, 42, key);
      assert.equal(cell.font, editedFont);
      assert.equal(sheet.getCell('B2').value, 'Edited header');
      assert.deepEqual(sheet.getCell('C5').value, { formula: 'C3*2', result: 84 });
    }
    for (const theme of [null, 'TableStyleLight3', undefined]) {
      table.theme = theme;
      table.commit();
      assert.equal(cell.value, 42);
      assert.equal(table.theme, theme === undefined ? 'TableStyleMedium2' : theme);
    }
    const copy = await new Workbook().xlsx.load(await source.xlsx.writeBuffer());
    const target = copy.getWorksheet();
    assert.equal(target.getCell('C3').value, 42);
    assert.equal(target.getCell('C3').font.italic, true);
    assert.deepEqual(target.getCell('C5').value, { formula: 'C3*2', result: 84 });
    assert.deepEqual(target.getTable('Sales').style, table.style);
  }
});

test('invalid table flags preserve the grid and committed flags until a corrected commit', () => {
  const book = new Workbook(),
    sheet = book.addWorksheet(),
    table = sheet.addTable(sales());
  sheet.getCell('C3').value = 42;
  table.style.showLastColumn = 'yes';
  assert.throws(() => table.commit(), /style flag/);
  assert.equal(table.metadata.style.showLastColumn, false);
  assert.equal(sheet.getCell('C3').value, 42);
  table.style.showLastColumn = true;
  table.commit();
  assert.equal(table.metadata.style.showLastColumn, true);
  assert.equal(sheet.getCell('C3').value, 42);
  table.style.showLastColumn = false;
  assert.equal(table.metadata.style.showLastColumn, true);
  table.addRow(['appended', 5, 1]);
  table.commit();
  assert.equal(sheet.getCell('C3').value, 4);
  assert.equal(sheet.getCell('B5').value, 'appended');
  assert.equal(table.metadata.style.showLastColumn, false);
});

test('explicit cacheState and column formatting still write when appearance changes', () => {
  const sheet = new Workbook().addWorksheet(),
    table = sheet.addTable(sales());
  sheet.getCell('C3').value = 42;
  table.cacheState();
  table.showFirstColumn = true;
  table.commit();
  assert.equal(sheet.getCell('C3').value, 4);
  table.getColumn(1).style = { font: { bold: true } };
  table.showRowStripes = false;
  table.commit();
  assert.equal(sheet.getCell('C3').font.bold, true);
});

test('shared appearance is live across commits and exports independently of pending layout edits', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet('Stock');
  const style = { theme: 'TableStyleDark5', showColumnStripes: true };
  const first = sheet.addTable({ ...sales(), style });
  const second = sheet.addTable({ ...sales(), style, name: 'Other', ref: 'G2' });
  first.ref = 'B9';
  first.commit();
  sheet.getCell('C10').value = 42;
  first.addColumn({ name: 'Extra' }, [1, 2]);
  first.addRow(['z', 2, 3, 4]);
  first.ref = 'B20';
  style.showFirstColumn = true;
  second.showLastColumn = true;
  const copy = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  assert.equal(copy.getTable('Sales').showFirstColumn, true);
  assert.equal(copy.getTable('Other').showLastColumn, true);
  assert.equal(copy.getTable('Sales').ref, 'B9');
  assert.equal(copy.getCell('C10').value, 42);
  assert.equal(copy.getTable('Sales').width, 3);
  assert.equal(first.style, style);
  assert.equal(second.style, style);
  assert.equal(style.showRowStripes, false);
  const model = book.model;
  const snapshot = model.worksheets[0].tables[0];
  assert.deepEqual(snapshot.style, style);
  assert.equal(snapshot.ref, 'B9');
  assert.deepEqual(snapshot.rows, sales().rows);
  style.showFirstColumn = false;
  const restored = new Workbook();
  restored.model = model;
  assert.equal(restored.getWorksheet().getTable('Sales').showFirstColumn, true);
  assert.equal(restored.getWorksheet().getCell('C10').value, 42);
  first.commit();
  assert.equal(first.style, style);
  assert.equal(sheet.getCell('E23').value, 4);
});

test('table appearance is captured once per table and validated before publishing or saving', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet();
  let reads = 0;
  const style = {
    get showRowStripes() {
      reads++;
      return true;
    },
  };
  const table = sheet.addTable({ ...sales(), style });
  assert.equal(reads, 1);
  assert.equal(sheet.model.tables[0].style.showRowStripes, true);
  assert.equal(reads, 2);
  await book.xlsx.writeBuffer();
  assert.equal(reads, 3);
  table.ref = 'J10';
  style.showLastColumn = 'yes';
  assert.throws(() => table.commit(), /style flag/);
  assert.throws(() => book.model, /style flag/);
  await assert.rejects(book.xlsx.writeBuffer(), /style flag/);
  assert.equal(sheet.getCell('C3').value, 4);
  assert.equal(table.metadata.style.showLastColumn, false);
  style.showLastColumn = true;
  style.theme = 5;
  await assert.rejects(book.xlsx.writeBuffer(), /table theme/);
  style.theme = null;
  const copy = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  assert.equal(copy.getTable('Sales').theme, null);
  assert.equal(copy.getTable('Sales').ref, 'B2');
  assert.equal(copy.getTable('Sales').showLastColumn, true);
  assert.equal(table.metadata.style.showLastColumn, false);
});

test('non-extensible table styles get an editable copy and replacements detach older inputs', async () => {
  for (const limit of [Object.freeze, Object.seal, Object.preventExtensions]) {
    const book = new Workbook(),
      sheet = book.addWorksheet();
    const style = limit({ theme: null });
    const table = sheet.addTable({ ...sales(), style });
    assert.notEqual(table.style, style);
    assert.equal(table.theme, null);
    table.showRowStripes = true;
    table.commit();
    assert.deepEqual(style, { theme: null });
    const replacement = { showFirstColumn: true };
    table.style = replacement;
    table.validate();
    assert.equal(table.style, replacement);
    assert.equal(table.theme, 'TableStyleMedium2');
    table.showFirstColumn = false;
    assert.equal(replacement.showFirstColumn, false);
    const copy = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
    assert.equal(copy.getTable('Sales').theme, 'TableStyleMedium2');
    assert.equal(copy.getTable('Sales').showRowStripes, false);
  }
});

test('filter-only commits preserve manual values, formulas and cell styles', async () => {
  const book = new Workbook();
  const options = sales();
  options.columns[1].style = { font: { bold: true } };
  book.addWorksheet().addTable(options);
  for (const source of [book, await new Workbook().xlsx.load(await book.xlsx.writeBuffer())]) {
    const sheet = source.getWorksheet();
    const table = sheet.getTable('Sales');
    const qty = table.getColumn(1);
    sheet.getCell('B2').value = 'Changed';
    const cell = sheet.getCell('C3');
    cell.value = 42;
    const font = { italic: true };
    cell.font = font;
    sheet.getCell('C5').value = { formula: 'C3*2', result: 84 };
    for (const flag of [false, true, undefined]) {
      qty.filterButton = flag;
      table.commit();
      assert.equal(cell.value, 42);
      assert.equal(cell.font, font);
      assert.equal(sheet.getCell('B2').value, 'Changed');
      assert.deepEqual(sheet.getCell('C5').value, { formula: 'C3*2', result: 84 });
      assert.equal(table.metadata.columns[1].filterButton, flag);
    }
    table.cacheState();
    qty.filterButton = true;
    table.commit();
    assert.equal(cell.value, 4);
    // A forced grid rewrite reapplies even a reloaded column style.
    assert.equal(cell.font.bold, true);
  }
});

test('live filter buttons follow committed fields through pending inserts and removals', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const table = sheet.addTable(sales());
  const qty = table.getColumn(1);
  const tax = table.getColumn(2);
  table.addColumn({ name: 'New', filterButton: true }, [7, 9], 0);
  qty.filterButton = false;
  tax.filterButton = true;
  const snapshot = () => book.model.worksheets[0].tables[0].columns;
  const flags = (columns) => columns.map((column) => column.filterButton);
  const before = snapshot();
  assert.deepEqual(flags(before), [undefined, false, true]);
  table.removeColumns(2);
  qty.filterButton = 'stale';
  assert.deepEqual(flags(snapshot()), [undefined, true, true]);
  assert.deepEqual(flags(before), [undefined, false, true]);
  const loaded = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const saved = loaded.getWorksheet().getTable('Sales');
  assert.deepEqual(
    saved.columns.map((c) => c.name),
    ['Item', 'Qty', 'Tax'],
  );
  assert.deepEqual(flags(saved.columns), [false, true, true]);
  table.commit();
  assert.deepEqual(flags(snapshot()), [true, undefined, true]);
  assert.equal(sheet.getCell('B3').value, 7);
});

test('invalid live filter buttons fail capture and commit without changing the grid', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const table = sheet.addTable(sales());
  const qty = table.getColumn(1);
  sheet.getCell('C3').value = 42;
  qty.filterButton = 'no';
  assert.throws(() => book.model, /Invalid table column/);
  await assert.rejects(book.xlsx.writeBuffer(), /Invalid table column/);
  assert.throws(() => table.commit(), /Invalid table column/);
  assert.equal(table.metadata.columns[1].filterButton, true);
  qty.filterButton = false;
  table.commit();
  assert.equal(sheet.getCell('C3').value, 42);
  assert.equal(table.metadata.columns[1].filterButton, false);
});

test('display names are live before commit without rewriting edited cells on commit', async () => {
  const seed = new Workbook();
  seed.addWorksheet().addTable(sales());
  for (const book of [seed, await new Workbook().xlsx.load(await seed.xlsx.writeBuffer())]) {
    const sheet = book.getWorksheet();
    const table = sheet.getTable('Sales');
    const cell = sheet.getCell('C3');
    cell.value = 42;
    sheet.getCell('C5').value = { formula: 'C3*2', result: 84 };
    for (const [setter, label] of [
      ['displayName', 'North'],
      ['displayNamename', 'South'],
    ]) {
      table[setter] = label;
      assert.equal(table.displayName, label);
      assert.equal(sheet.model.tables[0].displayName, label);
      const model = book.model;
      assert.equal(model.worksheets[0].tables[0].displayName, label);
      const restored = new Workbook();
      restored.model = model;
      assert.equal(restored.getWorksheet().getTable('Sales').displayName, label);
      assert.equal(restored.getWorksheet().getCell('C3').value, 42);
      table.commit();
      assert.equal(table.metadata.displayName, label);
      assert.equal(sheet.tables.Sales, table);
      assert.equal(cell.value, 42);
      assert.deepEqual(sheet.getCell('C5').value, { formula: 'C3*2', result: 84 });
    }
    table.cacheState();
    table.displayName = 'West';
    table.commit();
    assert.equal(cell.value, 4);
    assert.equal(sheet.getCell('C5').formula, 'SUBTOTAL(109,Sales[Qty])');
  }
});

test('display edits keep pending layout and structural name changes behind commit', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const table = sheet.addTable(sales());
  sheet.getCell('C3').value = 42;
  table.ref = 'F2';
  table.displayName = 'Report';
  const captured = book.model.worksheets[0].tables[0];
  assert.equal(captured.ref, 'B2');
  assert.equal(captured.displayName, 'Report');
  table.name = 'Moved';
  table.displayName = 'Revised';
  const old = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(old.getWorksheet().getTable('Sales').displayName, 'Sales');
  assert.equal(old.getWorksheet().getCell('C3').value, 42);
  table.commit();
  assert.equal(sheet.getCell('C3').value, null);
  assert.equal(sheet.getCell('G5').formula, 'SUBTOTAL(109,Moved[Qty])');
  const next = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(next.getWorksheet().getTable('Moved').displayName, 'Revised');
});

test('display names are validated once per capture and conflicts reject the entire export', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const first = sheet.addTable(sales());
  const second = book.addWorksheet().addTable({ ...sales(), name: 'Other' });
  const third = sheet.addTable({ ...sales(), name: 'Third', ref: 'F2' });
  sheet.getCell('C3').value = 42;
  for (const [label, expected] of [
    ['A1', /cell address/],
    ['bad label', /Invalid table name/],
    ['oThEr', /Duplicate table name/],
  ]) {
    first.displayName = label;
    assert.throws(() => book.model, expected);
    await assert.rejects(book.xlsx.writeBuffer(), expected);
    assert.throws(() => first.commit(), expected);
    assert.equal(first.metadata.displayName, 'Sales');
    assert.equal(sheet.getCell('C3').value, 42);
  }
  first.displayName = 'Label';
  third.displayName = 'LABEL';
  assert.throws(() => sheet.model, /Duplicate table name/);
  third.displayName = 'Third';
  second.displayName = 'label';
  assert.throws(() => book.model, /Duplicate table name/);
  await assert.rejects(book.xlsx.writeBuffer(), /Duplicate table name/);
  second.displayName = 'Other';
  let reads = 0;
  Object.defineProperty(first.model, 'displayName', {
    get() {
      reads++;
      return 'Label';
    },
  });
  assert.equal(book.model.worksheets[0].tables[0].displayName, 'Label');
  assert.equal(reads, 1);
  const loaded = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(reads, 2);
  assert.equal(loaded.getWorksheet().getTable('Sales').displayName, 'Label');
  assert.equal(loaded.getWorksheet().getCell('C3').value, 42);
});

test('calculated column metadata follows the field and preserves grid exceptions and totals', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const data = sales();
  const formula = 'Sales[[#This Row],[Qty]]*2';
  data.columns[2].calculatedColumnFormula = formula;
  data.rows[0][2] = { formula, result: 8 };
  const table = sheet.addTable(data);
  const verify = (target, addr, col) => {
    const field = target.getTable('Sales').getColumn(col);
    assert.equal(field.calculatedColumnFormula, formula);
    assert.equal(field.totalsRowFormula, 'SUM(D3:D4)');
    assert.deepEqual(target.getCell(addr + '3').value, { formula, result: 8 });
    assert.equal(target.getCell(addr + '4').value, 3);
    assert.equal(target.getCell(addr + '5').formula, 'SUM(D3:D4)');
  };
  verify(sheet, 'D', 2);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const restored = copy.getWorksheet();
  verify(restored, 'D', 2);
  const draft = restored.getTable('Sales');
  draft.addColumn({ name: 'Inserted' }, [1, 2], 1);
  draft.commit();
  verify(restored, 'E', 3);
  verify((await new Workbook().xlsx.load(await copy.xlsx.writeBuffer())).getWorksheet(), 'E', 3);
  const field = table.getColumn(2);
  sheet.getCell('D4').value = 19;
  field.calculatedColumnFormula = '1+1';
  table.commit();
  assert.equal(sheet.getCell('D4').value, 19);
  assert.equal(sheet.getCell('D3').formula, formula);
  const fresh = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  assert.equal(fresh.getTable('Sales').getColumn(2).calculatedColumnFormula, '1+1');
  assert.equal(fresh.getCell('D4').value, 19);
});

test('invalid calculated column edits leave committed cells intact and an invalid import keeps the cells', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const table = sheet.addTable(sales());
  const field = table.getColumn(2);
  for (const bad of ['==1', 'x'.repeat(8193), false]) {
    field.calculatedColumnFormula = bad;
    assert.throws(() => table.commit());
    assert.equal(sheet.getCell('D4').value, 3);
  }
  field.calculatedColumnFormula = undefined;
  field.calculatedColumnFormulaIsArray = true;
  assert.throws(() => table.commit());
  field.calculatedColumnFormula = '1';
  field.calculatedColumnFormulaIsArray = 'false';
  assert.throws(() => table.commit());
  const files = unzipSync(await book.xlsx.writeBuffer());
  const key = 'xl/tables/table1.xml';
  const xml = strFromU8(files[key]);
  assert.doesNotMatch(xml, /calculatedColumnFormula/);
  files[key] = strToU8(
    xml.replace(
      '<totalsRowFormula>',
      '<calculatedColumnFormula>=1</calculatedColumnFormula><totalsRowFormula>',
    ),
  );
  assert.equal(sheet.getCell('D4').value, 3);
  const copy = (await new Workbook().xlsx.load(zipSync(files))).getWorksheet();
  assert.equal(copy.getCell('D4').value, 3);
});

function leadingColumnTable(label) {
  const sheet = new Workbook().addWorksheet('Data');
  const table = sheet.addTable({
    name: 'Sales',
    ref: 'A1',
    totalsRow: true,
    columns: [
      { name: 'Item', ...(label !== undefined && { totalsRowLabel: label }) },
      { name: 'Amount', totalsRowFunction: 'sum', totalsRowResult: 12 },
    ],
    rows: [['A', 12]],
  });
  return { sheet, table };
}

test('a generated totals label follows the first position across insertions and removals', async () => {
  const { sheet, table } = leadingColumnTable();
  const item = table.getColumn(0);
  assert.equal(item.totalsRowLabel, 'Total');
  table.validate();
  table.addColumn({ name: 'Region' }, ['West'], 0);
  table.commit();
  table.commit();
  assert.equal(sheet.getCell('A3').value, 'Total');
  assert.equal(sheet.getCell('B3').value, null);
  assert.equal(item.totalsRowLabel, undefined);
  assert.equal(sheet.getCell('C3').result, 12);
  const copy = await new Workbook().xlsx.load(await sheet.workbook.xlsx.writeBuffer());
  assert.equal(copy.getWorksheet().getTable('Sales').getColumn(1).totalsRowLabel, undefined);
  table.removeColumns(0);
  table.commit();
  assert.equal(item.totalsRowLabel, 'Total');
  assert.equal(sheet.getCell('A3').value, 'Total');
  assert.equal(sheet.getCell('B3').result, 12);
});

test('explicit totals labels stay attached to their fields, even when the text is Total', () => {
  for (const label of ['Orders', 'Total', '']) {
    for (const source of ['initial', 'handle', 'model']) {
      const { sheet, table } = leadingColumnTable(source === 'initial' ? label : undefined);
      if (source === 'handle') table.getColumn(0).totalsRowLabel = label;
      if (source === 'model') table.model.columns[0].totalsRowLabel = label;
      table.commit();
      table.addColumn({ name: 'Region' }, ['West'], 0);
      table.commit();
      assert.equal(sheet.getCell('B3').value, label);
      assert.equal(table.getColumn(1).totalsRowLabel, label);
    }
  }
});

test('failed edits keep automatic totals and imported labels stay explicit', async () => {
  const { sheet, table } = leadingColumnTable();
  const imported = await new Workbook().xlsx.load(await sheet.workbook.xlsx.writeBuffer());
  const other = imported.getWorksheet().getTable('Sales');
  other.addColumn({ name: 'Region' }, ['West'], 0);
  other.commit();
  assert.equal(imported.getWorksheet().getCell('B3').value, 'Total');
  table.addColumn({ name: 'Item' }, ['West'], 0);
  assert.throws(() => table.commit(), /Duplicate table column/);
  assert.equal(sheet.getCell('A3').value, 'Total');
  table.getColumn(0).name = 'Region';
  table.commit();
  assert.equal(sheet.getCell('B3').value, null);
});

test('changing the leading totals function clears and restores only the implicit label', () => {
  const { sheet, table } = leadingColumnTable();
  const item = table.getColumn(0);
  item.totalsRowFunction = 'count';
  table.commit();
  assert.equal(item.totalsRowLabel, undefined);
  assert.equal(sheet.getCell('A3').formula, 'SUBTOTAL(103,Sales[Item])');
  item.totalsRowFunction = 'none';
  table.commit();
  assert.equal(item.totalsRowLabel, 'Total');
  assert.equal(sheet.getCell('A3').value, 'Total');
  assert.equal(
    Object.getOwnPropertyDescriptor(sheet.model.tables[0].columns[0], 'totalsRowLabel')?.value,
    'Total',
  );
});

test('table names accept combining marks and a leading backslash in formulas and names', async () => {
  const book = new Workbook();
  let sheet = book.addWorksheet('a');
  for (const [name, ref] of [
    ['तालिका1', 'A1'],
    ['\\Tab', 'D1'],
  ]) {
    const table = sheet.addTable({
      name,
      ref,
      totalsRow: true,
      columns: [
        { name: 'H', totalsRowFunction: 'sum', calculatedColumnFormula: `SUM(${name}[H])` },
      ],
      rows: [[1]],
    });
    assert.equal(table.getFormula(table.columns[0]), `SUBTOTAL(109,${name}[H])`);
  }
  const formulas = [{ name: 'Total', formula: 'SUM(तालिका1[H])+SUM(\\Tab[H])' }];
  book.model = { ...book.model, definedNameFormulas: formulas };
  sheet = book.getWorksheet('a');
  const loaded = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const next = loaded.getWorksheet('a');
  for (const name of ['तालिका1', '\\Tab']) {
    assert.equal(next.getTable(name).name, name);
    assert.equal(next.getTable(name).columns[0].calculatedColumnFormula, `SUM(${name}[H])`);
  }
  assert.equal(next.getCell('A3').formula, 'SUBTOTAL(109,तालिका1[H])');
  assert.deepEqual(loaded.model.definedNameFormulas, formulas);
  for (const name of ['A1', 'R1C1', 'c', 'R', '1a', 'a b', 'ा'])
    assert.throws(() => sheet.addTable({ ...sales(), name, ref: 'H1' }), /table name/i);
});

test('an unusable imported table name falls back to a usable display name', async () => {
  const book = new Workbook();
  book.addWorksheet('a').addTable(sales());
  const bytes = await book.xlsx.writeBuffer();
  const load = async (name, displayName) => {
    const parts = unzipSync(new Uint8Array(bytes));
    const xml = strFromU8(parts['xl/tables/table1.xml'])
      .replace(' name="Sales"', ` name="${name}"`)
      .replace(' displayName="Sales"', ` displayName="${displayName}"`);
    parts['xl/tables/table1.xml'] = strToU8(xml);
    const loaded = await new Workbook().xlsx.load(zipSync(parts));
    return loaded.getWorksheet('a').getTables();
  };
  for (const name of ['Table 1', 'A1']) {
    const [table] = await load(name, 'Label');
    assert.deepEqual([table.name, table.displayName], ['Label', 'Label']);
  }
  assert.deepEqual(await load('Table 1', 'R1C1'), []);
});
