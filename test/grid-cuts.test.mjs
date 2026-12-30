import assert from 'node:assert/strict';
import test from 'node:test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { Workbook, stream } from '@thegu/excelts';

const reload = async (sheet) =>
  (await new Workbook().xlsx.load(await sheet.workbook.xlsx.writeBuffer())).getWorksheet();
const label = (n) => String.fromCharCode(64 + n);
const address = (row, col) => label(col) + row;

test('a deleted master leaves its value, style, note, link and rule in the rest of the merge', async () => {
  for (const [axis, before, merge, remaining, master] of [
    ['Rows', 1, 'B2:C5', 'B1:C3', 'B1'],
    ['Rows', 2, 'B2:C5', 'B2:C4', 'B2'],
    ['Columns', 1, 'B2:E3', 'A2:C3', 'A2'],
    ['Columns', 2, 'B2:E3', 'B2:D3', 'B2'],
  ]) {
    const sheet = new Workbook().addWorksheet('Report');
    const title = sheet.getCell('B2');
    title.value = { text: 'Title', hyperlink: 'https://example.org/', tooltip: 'Open' };
    title.font = { bold: true, size: 14 };
    title.note = 'Checked';
    sheet.mergeCells(merge);
    sheet.dataValidations.add(merge, { type: 'list', formulae: ['"a,b"'] });
    sheet['splice' + axis](before, axis === 'Rows' ? 3 - before : 3 - before);
    for (const current of [sheet, await reload(sheet)]) {
      assert.deepEqual(current.model.merges, [remaining]);
      const cell = current.getCell(master);
      assert.deepEqual(cell.value, {
        text: 'Title',
        hyperlink: 'https://example.org/',
        tooltip: 'Open',
      });
      assert.equal(cell.font.size, 14);
      assert.equal(cell.note, 'Checked');
      assert.equal(cell.dataValidation.type, 'list');
      const last = current.getCell(remaining.split(':')[1]);
      assert.equal(last.master, cell);
      assert.equal(last.font.bold, true);
    }
    // The former handle no longer reaches the worksheet.
    assert.throws(() => (title.value = 'lost'), /Detached cell/);
    sheet.unMergeCells(master);
    assert.equal(sheet.getCell(master).font.bold, true);
  }
});

test('replacing the lines of a master moves its value and a rule of its own below them', () => {
  for (const rule of ['A2', 'A2:A5', 'A1:A9']) {
    const sheet = new Workbook().addWorksheet();
    sheet.getCell('A2').value = 'kept';
    sheet.mergeCells('A2:A5');
    sheet.dataValidations.add(rule, { type: 'whole', operator: 'equal', formulae: [1] });
    sheet.spliceRows(2, 2, ['new'], ['next']);
    assert.deepEqual(sheet.model.merges, ['A4:A5']);
    assert.deepEqual(sheet.getColumn(1).values.slice(1), [, 'new', 'next', 'kept', 'kept']);
    assert.equal(sheet.getCell('A4').dataValidation?.type, 'whole');
    assert.equal(sheet.getCell('A2').dataValidation?.type, rule === 'A1:A9' ? 'whole' : undefined);
    assert.equal(sheet.getCell('A5').dataValidation?.type, rule === 'A2' ? undefined : 'whole');
  }
});

test('a merge with one remaining cell ends and the cell keeps the content', async () => {
  for (const [start, count] of [
    [1, 3],
    [2, 2],
    [3, 2],
  ]) {
    const sheet = new Workbook().addWorksheet();
    sheet.getCell('B2').value = 'value';
    sheet.getCell('B2').numFmt = '@';
    sheet.mergeCells('B2:B4');
    sheet.getCell('B4');
    sheet.spliceRows(start, count);
    const row = start === 1 ? 1 : 2;
    for (const current of [sheet, await reload(sheet)]) {
      const cell = current.getCell(row, 2);
      assert.equal(current.hasMerges, false);
      assert.equal(cell.isMerged, false);
      assert.equal(cell.value, 'value');
      assert.equal(cell.numFmt, '@');
      assert.equal(current.rowCount, row);
    }
    sheet.getCell(row, 2).value = 'edited';
    assert.equal(sheet.getCell(row, 2).value, 'edited');
  }
});

test('lines inserted inside merges join them without allocating cells or overlapping', async () => {
  const sheet = new Workbook().addWorksheet();
  sheet.getCell('A1').value = 'tall';
  sheet.mergeCells('A1:A4');
  sheet.getCell('B2').value = 'block';
  sheet.mergeCells('B2:C3');
  sheet.getCell('D3').value = 'below';
  sheet.mergeCells('D3:D4');
  const row = sheet.insertRow(3, [null, undefined, null, , 'free']);
  assert.deepEqual(
    row.allocatedCells().map((cell) => cell.address),
    ['E3'],
  );
  sheet.spliceColumns(3, 0, [], [null, null]);
  for (const current of [sheet, await reload(sheet)]) {
    assert.deepEqual(current.model.merges.toSorted(), ['A1:A5', 'B2:E4', 'F4:F5']);
    assert.equal(current.getCell('D3').master.address, 'B2');
    assert.equal(current.getCell('A3').value, 'tall');
    assert.equal(current.getCell('G3').value, 'free');
    assert.equal(current.getCell('F3').value, null);
  }
});

test('a supplied value never disappears inside a merge and a rejected edit changes nothing', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  sheet.columns = [{ key: 'id' }, { key: 'name' }, { key: 'note' }];
  sheet.getCell('B2').value = 'group';
  sheet.mergeCells('B2:C4');
  sheet.getCell('D1').value = { formula: 'E1', shareType: 'shared', ref: 'D1:D5' };
  sheet.getCell('D5').value = { sharedFormula: 'D1' };
  sheet.mergeCells('E3:H3');
  sheet.getCell('E3').value = 'wide';
  book.definedNames.add('Data!$A$5', 'Below');
  const before = JSON.stringify(sheet.model);
  const held = sheet.getCell('D5');
  for (const edit of [
    () => sheet.insertRow(3, [1, 'hidden']),
    () => sheet.insertRow(4, { id: 1, note: 0 }),
    () => sheet.insertRows(3, [[1], [2, null, false]]),
    () => sheet.spliceRows(3, 1, [1, '']),
    () => sheet.spliceColumns(3, 0, [null, null, 'hidden']),
    () => sheet.spliceColumns(6, 1, [null, null, 'hidden']),
    () => sheet.getRow(3).splice(6, 0, 'hidden'),
    () => sheet.getRow(3).splice(6, 2, null, 'hidden'),
  ]) {
    assert.throws(edit, /^Error: Cannot insert a value at [A-H]\d into merged cells/);
    assert.equal(JSON.stringify(sheet.model), before);
    assert.equal(sheet.getCell('D5'), held);
    assert.deepEqual(book.definedNames.getRanges('Below').ranges, ['Data!$A$5']);
  }
  sheet.insertRow(3, { id: 1, name: null, note: undefined });
  assert.deepEqual(sheet.model.merges, ['B2:C5', 'E4:H4']);
  assert.equal(sheet.getCell('A3').value, 1);
});

test('ten thousand merges change in one edit', () => {
  const sheet = new Workbook().addWorksheet();
  for (let row = 1; row <= 20_000; row += 2) {
    sheet.getCell(row, 1).value = row;
    sheet.mergeCells(row, 1, row, 3);
  }
  sheet.spliceColumns(1, 1);
  assert.equal(sheet.mergedRanges.length, 10_000);
  assert.equal(sheet.mergedRanges.at(-1).range, 'A19999:B19999');
  assert.equal(sheet.getCell('B19999').value, 19_999);
  sheet.spliceColumns(2, 1);
  assert.equal(sheet.hasMerges, false);
  assert.equal(sheet.getCell('A777').value, 777);
});

// The remaining cells of a group as an ordinary array splice, then the text of
// the master shifted by each cell's distance after the edit.
function remainingGroup(axis, start, remove, insert) {
  const lines = Array.from({ length: 8 }, (_, i) => i + 1);
  lines.splice(start - 1, remove, ...Array(insert).fill(0));
  const result = [];
  lines.forEach((former, i) => {
    if (former < 3 || former > 5) return;
    for (const other of [3, 4])
      result.push(
        axis === 'Rows'
          ? { from: [former, other], to: [i + 1, other] }
          : { from: [other, former], to: [other, i + 1] },
      );
  });
  return result;
}

for (const axis of ['Rows', 'Columns'])
  test(
    'every cut of a shared group through ' + axis.toLowerCase() + ' keeps the expressions',
    async () => {
      for (let start = 1; start <= 6; start++)
        for (let remove = 0; remove <= 4; remove++)
          for (let insert = 0; insert <= 2; insert++) {
            const sheet = new Workbook().addWorksheet();
            const range = axis === 'Rows' ? 'C3:D5' : 'C3:E4';
            sheet.fillFormula(range, 'A1+$B$2', (row, col) => row * 10 + col);
            const link = { hyperlink: 'https://example.org/', tooltip: 'Open' };
            const linked = sheet.getCell('D4');
            linked.value = { ...linked.value, ...link };
            sheet['splice' + axis](start, remove, ...Array(insert).fill([]));
            const cells = remainingGroup(axis, start, remove, insert);
            const [row, col] = cells.find(({ from }) => from[0] === 3 && from[1] === 3)?.to ?? [
              3, 3,
            ];
            // A group that moves keeps its text. Other cells follow the master's position.
            for (const current of [sheet, ...(remove === 2 ? [await reload(sheet)] : [])]) {
              for (const { from, to } of cells) {
                const cell = current.getCell(...to);
                const source = [to[0] - row + 1, to[1] - col + 1];
                const text = (Math.min(...source) < 1 ? '#REF!' : address(...source)) + '+$B$2';
                assert.equal(cell.formula, text, JSON.stringify({ start, remove, insert, to }));
                assert.equal(cell.result, from[0] * 10 + from[1]);
                assert.equal(
                  cell.hyperlink,
                  from[0] === 4 && from[1] === 4 ? link.hyperlink : undefined,
                );
              }
              let count = 0;
              current.eachRow((r) => r.eachCell(() => count++));
              assert.equal(count, cells.length);
            }
          }
    },
  );

test('a cut that keeps the master keeps the links and adjusts the declared range', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.fillFormula('C2:C6', 'A2*2', [2, 4, 6, 8, 10]);
  sheet.insertRow(4, [7]);
  assert.equal(sheet.getCell('C2').value.ref, 'C2:C7');
  assert.equal(sheet.getCell('C4').value, null);
  assert.deepEqual(sheet.getCell('C5').value, { sharedFormula: 'C2', result: 6 });
  assert.equal(sheet.getCell('C5').formula, 'A5*2');
  sheet.spliceRows(4, 2);
  assert.equal(sheet.getCell('C2').value.ref, 'C2:C5');
  assert.equal(sheet.getCell('C4').result, 8);
  sheet.spliceRows(1, 2);
  // Without the master each cell has its own expression.
  assert.deepEqual(
    sheet.getColumn(3).values.slice(1),
    [4, 8, 10].map((result, i) => ({ formula: `A${i + 1}*2`, result })),
  );
});

test('a splice within one row leaves the other rows of a shared group valid', async () => {
  const fixture = () => {
    const sheet = new Workbook().addWorksheet();
    sheet.fillFormula('B2:D3', 'A1+1', [1, 2, 3, 4, 5, 6]);
    return sheet;
  };
  const upper = fixture();
  upper.getRow(2).splice(1, 0, 'new');
  const lower = fixture();
  lower.getRow(3).splice(2, 1);
  const removed = fixture();
  removed.getRow(2).splice(2, 1);
  for (const sheet of [upper, await reload(upper)]) {
    assert.deepEqual(
      ['C2', 'D2', 'E2', 'B3', 'D3'].map((key) => [
        sheet.getCell(key).formula,
        sheet.getCell(key).result,
      ]),
      [
        ['A1+1', 1],
        ['B1+1', 2],
        ['C1+1', 3],
        ['A2+1', 4],
        ['C2+1', 6],
      ],
    );
  }
  for (const sheet of [lower, await reload(lower)]) {
    assert.equal(sheet.getCell('D2').formula, 'C1+1');
    assert.deepEqual(sheet.getCell('B3').value, { formula: 'A2+1', result: 5 });
    assert.deepEqual(sheet.getCell('C3').value, { formula: 'B2+1', result: 6 });
    assert.equal(sheet.getCell('D3').value, null);
  }
  for (const sheet of [removed, await reload(removed)]) {
    assert.deepEqual(sheet.getCell('B2').value, { formula: 'A1+1', result: 2 });
    assert.deepEqual(sheet.getCell('D3').value, { formula: 'C2+1', result: 6 });
  }
});

test('the formula of a merged master survives the cut of both', async () => {
  const sheet = new Workbook().addWorksheet();
  sheet.fillFormula('B2:B2', 'A2*2', [4]);
  sheet.getCell('B2').value = { formula: 'A2*2', shareType: 'shared', ref: 'B2:B5', result: 4 };
  sheet.mergeCells('B2:B4');
  sheet.getCell('B5').value = { sharedFormula: 'B2', result: 10 };
  sheet.spliceRows(2, 1);
  for (const current of [sheet, await reload(sheet)]) {
    assert.deepEqual(current.model.merges, ['B2:B3']);
    assert.deepEqual(current.getCell('B2').value, { formula: 'A2*2', result: 4 });
    assert.deepEqual(current.getCell('B4').value, { formula: 'A4*2', result: 10 });
  }
});

test('an array formula group refuses every partial edit', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.fillFormula('B2:C3', 'E2:F3*2', [1, 2, 3, 4], 'array');
  const before = JSON.stringify(sheet.model);
  for (const edit of [
    () => sheet.insertRow(3, []),
    () => sheet.spliceRows(3, 1),
    () => sheet.spliceRows(2, 1, []),
    () => sheet.spliceColumns(3, 0, []),
    () => sheet.getRow(2).splice(1, 1),
    () => sheet.duplicateRow(2, 1, true),
    () => sheet.duplicateRow(2, 1),
    () => sheet.duplicateRow(1, 1),
  ]) {
    assert.throws(edit, /Cannot change part of the array formula group B2:C3/);
    assert.equal(JSON.stringify(sheet.model), before);
  }
  sheet.insertRow(4, []);
  sheet.insertRow(2, []);
  assert.equal(sheet.getCell('B3').value.ref, 'B3:C4');
});

function tableSheet(options) {
  const sheet = new Workbook().addWorksheet('Report');
  sheet.getCell('B1').value = 'title';
  const table = sheet.addTable({
    name: 'Sales',
    ref: 'B3',
    totalsRow: true,
    columns: [
      { name: 'Team', totalsRowLabel: 'Total', filterButton: true, filters: { values: ['a'] } },
      { name: 'Sold', totalsRowFunction: 'sum', totalsRowResult: 6 },
      {
        name: 'Twice',
        calculatedColumnFormula: 'Sales[[#This Row],[Sold]]*2',
        totalsRowFunction: 'none',
      },
    ],
    rows: [
      ['a', 1, { formula: 'C4*2', shareType: 'shared', ref: 'D4:D6', result: 2 }],
      ['b', 2, { sharedFormula: 'D4', result: 4 }],
      ['c', 3, { sharedFormula: 'D4', result: 6 }],
    ],
    ...options,
  });
  sheet.getCell('B9').value = 'below';
  return { sheet, table };
}

test('row edits inside a table resize it with its filter, formulas and totals', async () => {
  const { sheet, table } = tableSheet();
  const team = table.columns[0];
  sheet.insertRow(4, [null, 'first', 10]);
  sheet.insertRow(8, [null, 'last', 20]);
  sheet.spliceRows(6, 1);
  sheet.duplicateRow(5, 1, true);
  const teams = ['first', 'a', 'a', 'c', 'last'];
  const check = (current) => {
    const live = current.getTable('Sales');
    assert.equal(live.model.tableRef, 'B3:D9');
    assert.equal(live.model.autoFilterRef, 'B3:D8');
    assert.deepEqual(
      live.rows.map((row) => row[0]),
      teams,
    );
    assert.deepEqual(current.getColumn(2).values.slice(3), ['Team', ...teams, 'Total', , 'below']);
    assert.equal(current.getCell('C9').formula, 'SUBTOTAL(109,Sales[Sold])');
    assert.equal(current.getCell('C9').result, 6);
    assert.deepEqual(live.getColumn(0).filters, { values: ['a'] });
    assert.equal(live.columns[2].calculatedColumnFormula, 'Sales[[#This Row],[Sold]]*2');
    for (const [row, formula] of [
      [5, 'C4*2'],
      [6, 'C5*2'],
      [7, 'C6*2'],
    ])
      assert.equal(current.getCell(row, 4).formula, formula);
  };
  assert.equal(table.columns[0], team);
  check(sheet);
  table.commit();
  check(sheet);
  check(await reload(sheet));
  const clone = new Workbook();
  clone.model = sheet.workbook.model;
  check(clone.getWorksheet());
  // A later structural commit writes every stored row again.
  table.addRow(['new', 5, null]);
  table.commit();
  assert.equal(sheet.getCell('B9').value, 'new');
  assert.equal(sheet.getCell('D7').formula, 'C6*2');
  assert.equal(sheet.getCell('B10').value, 'Total');
});

test('rows after a table stay outside and replaced data rows stay inside', () => {
  const { sheet, table } = tableSheet({ totalsRow: false });
  sheet.insertRow(7, [null, 'outside']);
  assert.equal(table.model.tableRef, 'B3:D6');
  sheet.spliceRows(6, 2, [null, 'replaced', 9], [null, 'still outside'], [null, 'too']);
  assert.equal(table.model.tableRef, 'B3:D6');
  assert.deepEqual(table.rows.at(-1), ['replaced', 9, null]);
  sheet.duplicateRow(6, 1, true);
  assert.equal(table.model.tableRef, 'B3:D6');
  sheet.duplicateRow(3, 1, true);
  assert.equal(table.model.tableRef, 'B3:D7');
  assert.deepEqual(table.rows[0], ['Team', 'Sold', 'Twice']);
  sheet.spliceRows(5, 6);
  assert.equal(table.model.tableRef, 'B3:D4');
  assert.equal(table.rows.length, 1);
});

test('a table without a header can lose its first rows', async () => {
  const { sheet, table } = tableSheet({
    headerRow: false,
    totalsRow: false,
    rows: [[1], [2], [3]],
  });
  sheet.spliceRows(2, 2, []);
  assert.equal(table.ref, 'B3');
  assert.equal(table.model.tableRef, 'B3:D4');
  assert.deepEqual(table.rows, [[2], [3]]);
  sheet.insertRow(3, []);
  assert.equal(table.model.tableRef, 'B4:D5');
  assert.equal((await reload(sheet)).getTable('Sales').model.tableRef, 'B4:D5');
});

test('table edits that Excel refuses leave the sheet and the table unchanged', () => {
  const { sheet, table } = tableSheet();
  const before = JSON.stringify(sheet.model);
  for (const [edit, message] of [
    [() => sheet.spliceRows(3, 1), /header row of table Sales/],
    [() => sheet.spliceRows(1, 3), /header row of table Sales/],
    [() => sheet.spliceRows(3, 1, []), /header row of table Sales/],
    [() => sheet.duplicateRow(2), /header row of table Sales/],
    [() => sheet.spliceRows(7, 1), /totals row of table Sales/],
    [() => sheet.duplicateRow(6), /totals row of table Sales/],
    [() => sheet.spliceRows(4, 3), /every data row of table Sales/],
    [() => sheet.spliceColumns(3, 1), /columns through table Sales/],
    [() => sheet.spliceColumns(3, 0, []), /columns through table Sales/],
    [() => sheet.getRow(4).splice(1, 0, 1), /columns through table Sales/],
    [() => sheet.insertRow(5, [null, NaN]), TypeError],
  ]) {
    assert.throws(edit, message);
    assert.equal(JSON.stringify(sheet.model), before);
    assert.equal(table.rows.length, 3);
  }
  table.addRow(['pending', 1, 1]);
  assert.throws(() => sheet.insertRow(5, []), /Commit pending table changes/);
  assert.throws(() => sheet.spliceRows(5, 1), /Commit pending table changes/);
  sheet.insertRow(1, []);
  table.commit();
  assert.equal(table.model.tableRef, 'B4:D9');
  sheet.spliceRows(4, 6);
  assert.equal(sheet.getTable('Sales'), undefined);
});

test('an inserted value is read before the table and its formulas change', () => {
  const { sheet, table } = tableSheet();
  const row = [null, 'typed'];
  Object.defineProperty(row, 2, {
    enumerable: true,
    get() {
      assert.equal(table.rows.length, 3);
      return sheet.getCell('B4').value.length;
    },
  });
  sheet.insertRow(5, row);
  assert.deepEqual(table.rows[1], ['typed', 1, null]);
  assert.equal(sheet.getCell('D7').formula, 'C7*2');
});

test('copied rows follow merges, groups and tables above and below them', async () => {
  for (const insert of [true, false]) {
    const sheet = new Workbook().addWorksheet();
    sheet.getCell('A2').value = 'tall';
    sheet.mergeCells('A2:A5');
    sheet.fillFormula('B2:C5', 'E2*2', (row, col) => row * 10 + col);
    sheet.getCell('D2').value = 'head';
    sheet.mergeCells('D2:E2');
    sheet.duplicateRow(2, 2, insert);
    const last = insert ? 7 : 5;
    for (const current of [sheet, await reload(sheet)]) {
      assert.deepEqual(current.model.merges.toSorted(), [`A2:A${last}`, 'D2:E2']);
      assert.equal(current.getCell('B2').value.ref, `B2:C${last}`);
      for (const row of [3, 4]) {
        assert.equal(current.getCell(row, 1).master.address, 'A2');
        assert.deepEqual(current.getCell(row, 3).value, { sharedFormula: 'B2', result: 23 });
        assert.equal(current.getCell(row, 3).formula, `F${row}*2`);
        assert.equal(current.getCell(row, 5).value, 'head');
        assert.equal(current.getCell(row, 5).isMerged, false);
      }
      assert.equal(current.getCell(last, 3).formula, `F${last}*2`);
      assert.equal(current.getCell(last, 3).result, 53);
    }
  }
});

test('overwriting the start or the end of a merge and a group loses no content', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.getCell('A1').value = 'source';
  sheet.getCell('B1').value = 1;
  sheet.getCell('A2').value = 'merged';
  sheet.mergeCells('A2:A4');
  sheet.fillFormula('B2:B4', 'C2+1', [1, 2, 3]);
  sheet.duplicateRow(1);
  assert.deepEqual(sheet.model.merges, ['A3:A4']);
  assert.equal(sheet.getCell('A2').value, 'source');
  assert.equal(sheet.getCell('A3').value, 'merged');
  assert.deepEqual(sheet.getCell('B4').value, { formula: 'C4+1', result: 3 });
  // The copy of the first merged row replaces the last one.
  sheet.duplicateRow(3);
  assert.equal(sheet.hasMerges, false);
  assert.equal(sheet.getCell('A3').value, 'merged');
  assert.equal(sheet.getCell('A4').value, 'merged');
});

test('a row handle stays at its position through row edits', async () => {
  const sheet = new Workbook().addWorksheet();
  sheet.addRows([['a'], ['b'], ['c'], ['d']]);
  sheet.getRow(2).height = 22;
  const rows = sheet.getRows(1, 4);
  sheet.insertRow(1, ['new']);
  assert.equal(sheet.getRow(3), rows[2]);
  assert.deepEqual(
    rows.map((row) => row.getCell(1).value),
    ['new', 'a', 'b', 'c'],
  );
  assert.deepEqual([rows[1].height, rows[2].height], [undefined, 22]);
  rows[2].getCell(1).value = 'edited';
  rows[2].font = { bold: true };
  rows[2].commit();
  assert.equal(sheet.getCell('A3').value, 'edited');
  assert.equal((await reload(sheet)).getCell('A3').value, 'edited');
  assert.equal(sheet.insertRow(4, ['returned']), rows[3]);
  sheet.duplicateRow(1, 1, true);
  assert.equal(rows[1].getCell(1).value, 'new');
  // Removed positions have no row left to edit.
  sheet.spliceRows(3, 5);
  assert.deepEqual(rows[2].values, [, 'a']);
  for (const write of [
    () => (rows[2].getCell(1).value = 1),
    () => (rows[2].getCell(9).value = 1),
    () => (rows[2].values = [1]),
    () => (rows[2].model = {}),
    () => (rows[2].height = 5),
    () => (rows[2].hidden = true),
    () => (rows[2].outlineLevel = 1),
    () => (rows[2].font = {}),
    () => rows[2].splice(1, 1),
    () => rows[2].commit(),
  ])
    assert.throws(write, /Detached (row|cell)/);
  assert.equal(sheet.rowCount, 2);
});

test('a write through a displaced cell handle fails instead of getting lost', () => {
  for (const edit of [
    (sheet) => sheet.insertRow(1, []),
    (sheet) => sheet.spliceRows(3, 1),
    (sheet) => sheet.spliceColumns(1, 0, []),
    (sheet) => sheet.spliceColumns(3, 1),
    (sheet) => sheet.getRow(3).splice(1, 1),
  ]) {
    const sheet = new Workbook().addWorksheet();
    const kept = sheet.getCell('A2');
    const cell = sheet.getCell('C3');
    cell.value = 'old';
    cell.numFmt = '0.00';
    edit(sheet);
    assert.equal(cell.value, 'old');
    assert.equal(cell.numFmt, '0.00');
    for (const write of [
      () => (cell.value = 'new'),
      () => (cell.note = 'new'),
      () => (cell.style = {}),
      () => (cell.numFmt = '0'),
      () => (cell.font = { bold: true }),
      () => (cell.style.font = { bold: true }),
      () => (cell.model = { address: 'C3', type: 0 }),
    ])
      assert.throws(write, /Detached cell|not extensible/);
    if (sheet.getCell('A2') === kept) kept.value = 'attached';
    sheet.getCell('C3').value = 'current';
    assert.equal(cell.value, 'old');
  }
});

test('row numbers accept canonical decimal text', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.addRows([['a'], ['b'], ['c']]);
  assert.equal(sheet.getRow('2'), sheet.getRow(2));
  assert.equal(sheet.findRow('3').getCell(1).value, 'c');
  assert.equal(sheet.findRow('9'), undefined);
  assert.deepEqual(
    sheet.getRows('2', 2).map((row) => row.number),
    [2, 3],
  );
  assert.equal(sheet.findRows('2', 2)[1].number, 3);
  assert.equal(sheet.insertRow('2', ['x']).number, 2);
  assert.equal(sheet.insertRows('2', [['y'], ['z']]).length, 2);
  sheet.spliceRows('4', 1);
  sheet.duplicateRow('1', 1, true);
  assert.deepEqual(sheet.getColumn(1).values.slice(1), ['a', 'a', 'y', 'z', 'b', 'c']);
  sheet.mergeCells('2', '2', '3', '3');
  assert.deepEqual(sheet.model.merges, ['B2:C3']);
  sheet.unMergeCells('2', '2', '3', '3');
  assert.equal(sheet.hasMerges, false);
  for (const row of ['0', '02', '-1', '1.5', ' 2', '2a', '', '1048577', null, true, [2]]) {
    assert.throws(() => sheet.getRow(row), RangeError);
    assert.throws(() => sheet.getRows(row, 1), RangeError);
    assert.throws(() => sheet.insertRow(row, []), RangeError);
    assert.throws(() => sheet.spliceRows(row, 1), RangeError);
    assert.throws(() => sheet.duplicateRow(row), RangeError);
  }
  assert.throws(() => sheet.mergeCells('1', 'A', '2', 'B'), RangeError);
  assert.throws(() => sheet.insertRow(0, []), RangeError);
  assert.throws(() => sheet.spliceRows(0, 1), RangeError);
  assert.throws(() => sheet.spliceRows(2), RangeError);
  assert.equal(sheet.rowCount, 6);
});

test('a streaming sheet cuts merges and groups before its first committed row', async () => {
  const writer = new stream.xlsx.WorkbookWriter({ useStyles: true });
  const sheet = writer.addWorksheet('Report');
  sheet.getCell('A2').value = 'group';
  sheet.mergeCells('A2:A4');
  sheet.fillFormula('B2:B4', 'C2*2', [2, 4, 6]);
  const row = sheet.getRow(2);
  sheet.insertRow(3, [null, 'between']);
  sheet.spliceRows(2, 1);
  assert.equal(sheet.getRow(2), row);
  row.commit();
  assert.throws(() => sheet.insertRow(4, []), /commit/);
  await writer.commit();
  const copy = (await new Workbook().xlsx.load(writer.stream.read())).getWorksheet();
  assert.deepEqual(copy.model.merges, ['A2:A4']);
  assert.equal(copy.getCell('A4').value, 'group');
  assert.equal(copy.getCell('B2').value, 'between');
  assert.deepEqual(copy.getCell('B4').value, { formula: 'C4*2', result: 6 });
});

test('formulas loaded from outside their shared range follow later edits', async () => {
  const source = new Workbook().addWorksheet('S');
  for (let row = 1; row <= 7; row++) source.getRow(row).values = [row, row];
  source.fillFormula('C1:C7', 'A1+B1', [2, 4, 6, 8, 10, 12, 14]);
  const files = unzipSync(await source.workbook.xlsx.writeBuffer());
  const path = 'xl/worksheets/sheet1.xml';
  // ExcelJS leaves the range of a group as it was when it inserts rows.
  files[path] = strToU8(strFromU8(files[path]).replace('ref="C1:C7"', 'ref="C1:C4"'));
  const sheet = (await new Workbook().xlsx.load(zipSync(files))).getWorksheet('S');
  sheet.spliceRows(2, 2);
  const formulas = (sheet) => [1, 2, 3, 4, 5].map((row) => sheet.getCell(row, 3).formula);
  const expected = ['A1+B1', 'A2+B2', 'A3+B3', 'A4+B4', 'A5+B5'];
  assert.deepEqual(formulas(sheet), expected);
  const copy = await new Workbook().xlsx.load(await sheet.workbook.xlsx.writeBuffer());
  assert.deepEqual(formulas(copy.getWorksheet('S')), expected);
});

test('a getter cannot move rows or columns while a row edit reads its values', () => {
  const nested = {
    splice: (sheet) => sheet.spliceRows(1, 1),
    insert: (sheet) => sheet.insertRow(5, ['nested']),
    duplicate: (sheet) => sheet.duplicateRow(1, 1, true),
    columns: (sheet) => sheet.spliceColumns(1, 0, ['nested']),
  };
  const outer = {
    replace: (sheet, values) => sheet.spliceRows(3, 1, values),
    shrink: (sheet, values) => sheet.spliceRows(3, 2, values),
    insert: (sheet, values) => sheet.insertRow(3, values),
  };
  for (const [name, edit] of Object.entries(outer))
    for (const [kind, change] of Object.entries(nested)) {
      const sheet = new Workbook().addWorksheet();
      for (let row = 1; row <= 6; row++) sheet.addRow([row]);
      const values = Object.defineProperty([], 0, {
        enumerable: true,
        get() {
          change(sheet);
          return 'new';
        },
      });
      assert.throws(() => edit(sheet, values), /while a row edit reads its values/, name + kind);
      assert.deepEqual(sheet.getColumn(1).values.slice(1), [1, 2, 3, 4, 5, 6]);
      // The sheet accepts edits again.
      change(sheet);
    }
});

test('a row held from a getter rejects writes when its edit fails', () => {
  for (const edit of ['insertRow', 'spliceRows']) {
    const sheet = new Workbook().addWorksheet();
    for (let row = 1; row <= 5; row++) sheet.addRow([row]);
    sheet.mergeCells('A2:A4');
    const held = [];
    const values = ['value', Symbol('invalid')];
    Object.defineProperty(values, 0, {
      enumerable: true,
      get() {
        held.push(sheet.getRow(3), sheet.getRow(6));
        return 'value';
      },
    });
    assert.throws(() =>
      edit === 'insertRow' ? sheet.insertRow(3, values) : sheet.spliceRows(3, 0, values),
    );
    assert.equal(held.length, 2);
    for (const row of held) {
      assert.notEqual(row, sheet.getRow(row.number));
      assert.throws(() => (row.getCell(3).value = 'lost'), /Detached/);
    }
    assert.deepEqual(sheet.getColumn(1).values.slice(1), [1, 2, 2, 2, 5]);
  }
});
