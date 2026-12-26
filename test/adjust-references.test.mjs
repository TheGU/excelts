import test from 'node:test';
import assert from 'node:assert/strict';
import ExcelTS from '../lib/index.js';

const { Workbook } = ExcelTS;

const book = (...names) => {
  const workbook = new Workbook();
  workbook.adjustReferences = true;
  return [workbook, ...names.map((name) => workbook.addWorksheet(name))];
};
const reload = async (workbook) => {
  const copy = new Workbook();
  await copy.xlsx.load(await workbook.xlsx.writeBuffer());
  return copy;
};
const texts = (sheet, ...addresses) => addresses.map((address) => sheet.getCell(address).formula);

test('the setting is off by default and takes a boolean', () => {
  const workbook = new Workbook();
  assert.equal(workbook.adjustReferences, false);
  for (const value of ['yes', 1, {}])
    assert.throws(() => (workbook.adjustReferences = value), TypeError);
  assert.equal(workbook.adjustReferences, false);
  workbook.adjustReferences = true;
  assert.throws(() => (workbook.adjustReferences = 'no'), TypeError);
  assert.equal(workbook.adjustReferences, true);
  workbook.adjustReferences = undefined;
  assert.equal(workbook.adjustReferences, false);
});

test('models and files do not carry the setting, and a load does not change it', async () => {
  const [workbook, sheet] = book('Data');
  sheet.getCell('A1').value = 1;
  assert.equal('adjustReferences' in workbook.model, false);
  const other = new Workbook();
  other.model = workbook.model;
  assert.equal(other.adjustReferences, false);
  await workbook.xlsx.load(await workbook.xlsx.writeBuffer());
  assert.equal(workbook.adjustReferences, true);
});

test('without the setting formulas keep their text', () => {
  const workbook = new Workbook();
  const sheet = workbook.addWorksheet('Data');
  const other = workbook.addWorksheet('Other');
  sheet.getCell('A1').value = { formula: 'SUM(A2:A5)' };
  other.getCell('A1').value = { formula: 'Data!A5' };
  sheet.insertRow(3, []);
  assert.deepEqual(
    [sheet.getCell('A1').formula, other.getCell('A1').formula],
    ['SUM(A2:A5)', 'Data!A5'],
  );
});

test('formulas of every sheet follow inserted and deleted rows', async () => {
  const [workbook, sheet, other] = book('Data', "It's");
  sheet.getCell('A1').value = { formula: 'SUM(A2:A5)', result: 10 };
  sheet.getCell('B7').value = { formula: "A5*$A$2+'It''s'!A5" };
  other.getCell('C3').value = { formula: 'Data!A5+A5+data!A1:A3' };
  sheet.insertRows(3, [[], []]);
  assert.deepEqual(texts(sheet, 'A1', 'B9'), ['SUM(A2:A7)', "A7*$A$2+'It''s'!A5"]);
  assert.equal(sheet.getCell('A1').result, 10);
  assert.deepEqual(texts(other, 'C3'), ['Data!A7+A5+data!A1:A5']);
  sheet.spliceRows(7, 1);
  assert.deepEqual(texts(sheet, 'A1', 'B8'), ['SUM(A2:A6)', "#REF!*$A$2+'It''s'!A5"]);
  assert.deepEqual(texts(other, 'C3'), ['Data!#REF!+A5+data!A1:A5']);
  const copy = await reload(workbook);
  assert.deepEqual(texts(copy.getWorksheet('Data'), 'A1', 'B8'), texts(sheet, 'A1', 'B8'));
});

test('formulas follow inserted and deleted columns', () => {
  const [, sheet, other] = book('Data', 'Other');
  sheet.getCell('A1').value = { formula: 'SUM(B1:D1)+D2' };
  sheet.getCell('F1').value = { formula: 'SUM(B:B)+C3+5:5' };
  other.getCell('A1').value = { formula: 'Data!$D$9' };
  sheet.spliceColumns(3, 0, []);
  assert.deepEqual(texts(sheet, 'A1', 'G1'), ['SUM(B1:E1)+E2', 'SUM(B:B)+D3+5:5']);
  assert.deepEqual(texts(other, 'A1'), ['Data!$E$9']);
  sheet.spliceColumns(4, 1);
  assert.deepEqual(texts(sheet, 'A1', 'F1'), ['SUM(B1:D1)+D2', 'SUM(B:B)+#REF!+5:5']);
});

test('a replaced row keeps its references, and an inserted formula is taken as given', () => {
  const [, sheet] = book('Data');
  sheet.getCell('A1').value = { formula: 'A5+A6+A7' };
  sheet.spliceRows(5, 2, [1], [2], [{ formula: 'A7+A8' }]);
  assert.deepEqual(texts(sheet, 'A1', 'A7'), ['A5+A6+A8', 'A7+A8']);
});

test('an inserting copy repeats the formula of its source after the edit', () => {
  const [, sheet] = book('Data');
  sheet.getCell('A2').value = { formula: 'SUM(B1:B9)+B2' };
  sheet.duplicateRow(2, 2, true);
  assert.deepEqual(texts(sheet, 'A2', 'A3', 'A4'), Array(3).fill('SUM(B1:B11)+B2'));
  // Overwriting the next row moves nothing.
  sheet.duplicateRow(2, 1, false);
  assert.equal(sheet.getCell('A3').formula, 'SUM(B1:B11)+B2');
});

const shared = (sheet, ref, formula) => {
  const [first, last] = ref.split(':');
  const [top, bottom] = [first, last].map((text) => Number(/\d+/.exec(text)[0]));
  const column = first[0];
  sheet.getCell(first).value = { formula, shareType: 'shared', ref };
  for (let row = top + 1; row <= bottom; row++)
    sheet.getCell(column + row).value = { sharedFormula: first };
};
const kinds = (sheet, column, from, to) =>
  Array.from({ length: to - from + 1 }, (_, i) => {
    const { value } = sheet.getCell(column + (from + i));
    return value?.sharedFormula ?? value?.ref ?? value?.formula;
  });

test('a shared group stays shared while every follower agrees with its master', async () => {
  const [workbook, sheet] = book('Data');
  shared(sheet, 'C2:C6', 'A2*$B$9');
  sheet.insertRow(4, []);
  assert.deepEqual(kinds(sheet, 'C', 2, 7), ['C2:C7', 'C2', undefined, 'C2', 'C2', 'C2']);
  assert.deepEqual(texts(sheet, 'C2', 'C3', 'C5', 'C7'), [
    'A2*$B$10',
    'A3*$B$10',
    'A5*$B$10',
    'A7*$B$10',
  ]);
  const copy = (await reload(workbook)).getWorksheet('Data');
  assert.deepEqual(texts(copy, 'C2', 'C5', 'C7'), ['A2*$B$10', 'A5*$B$10', 'A7*$B$10']);
});

test('followers that differ after an edit get a formula of their own', async () => {
  const [workbook, sheet, other] = book('Data', 'Other');
  // Each row reads the row above.
  shared(sheet, 'C2:C6', 'A1+1');
  shared(other, 'C2:C6', 'Data!A1+1');
  sheet.insertRow(4, []);
  assert.deepEqual(texts(sheet, 'C2', 'C3', 'C5', 'C6', 'C7'), [
    'A1+1',
    'A2+1',
    'A3+1',
    'A5+1',
    'A6+1',
  ]);
  assert.deepEqual(kinds(sheet, 'C', 2, 7), ['C2:C7', 'C2', undefined, 'A3+1', 'C2', 'C2']);
  assert.deepEqual(texts(other, 'C2', 'C3', 'C4', 'C5', 'C6'), [
    'Data!A1+1',
    'Data!A2+1',
    'Data!A3+1',
    'Data!A5+1',
    'Data!A6+1',
  ]);
  assert.deepEqual(kinds(other, 'C', 2, 6), ['C2:C6', 'C2', 'C2', 'Data!A5+1', 'Data!A6+1']);
  const copy = await reload(workbook);
  for (const name of ['Data', 'Other'])
    assert.deepEqual(
      texts(copy.getWorksheet(name), 'C2', 'C3', 'C4', 'C5', 'C6'),
      texts(workbook.getWorksheet(name), 'C2', 'C3', 'C4', 'C5', 'C6'),
    );
});

test('a deleted master leaves its followers with their own references', () => {
  const [, sheet] = book('Data');
  shared(sheet, 'C2:C5', 'A1+B2');
  sheet.spliceRows(2, 1);
  assert.deepEqual(texts(sheet, 'C2', 'C3', 'C4'), ['#REF!+B2', 'A2+B3', 'A3+B4']);
});

test('array and dynamic formulas move with their range', () => {
  const [, sheet] = book('Data');
  sheet.fillFormula('C5:C7', 'A5:A7*B1', undefined, 'array');
  sheet.insertRow(3, []);
  assert.deepEqual(
    [sheet.getCell('C6').value.formula, sheet.getCell('C6').value.ref],
    ['A6:A8*B1', 'C6:C8'],
  );
});

test('a merge that loses its first cell keeps the formula and its references', () => {
  const [, sheet] = book('Data');
  sheet.mergeCells('A2:A5');
  sheet.getCell('A2').value = { formula: 'C2+C9' };
  sheet.spliceRows(2, 2);
  assert.equal(sheet.getCell('A2').formula, '#REF!+C7');
});

test('stored rows and column formulas of tables follow as well', async () => {
  const [workbook, sheet, other] = book('Data', 'Other');
  const table = (target, name, ref, source) =>
    target.addTable({
      name,
      ref,
      totalsRow: true,
      columns: [
        { name: 'Item', totalsRowLabel: 'Sum' },
        {
          name: 'Value',
          totalsRowFunction: 'custom',
          totalsRowFormula: `SUM(${source}$H$5:$H$9)`,
          calculatedColumnFormula: `${source}$H$8*2`,
        },
      ],
      rows: [
        ['a', { formula: `${source}$H$8*2` }],
        ['b', { formula: `${source}$H$8*2` }],
      ],
    });
  table(sheet, 'First', 'A2', '');
  table(other, 'Second', 'A2', 'Data!');
  sheet.insertRow(7, []);
  for (const [target, name, source] of [
    [sheet, 'First', ''],
    [other, 'Second', 'Data!'],
  ]) {
    assert.deepEqual(texts(target, 'B3', 'B4', 'B5'), [
      `${source}$H$9*2`,
      `${source}$H$9*2`,
      `SUM(${source}$H$5:$H$10)`,
    ]);
    const { columns, rows } = target.getTable(name).model;
    assert.equal(columns[1].totalsRowFormula, `SUM(${source}$H$5:$H$10)`);
    assert.equal(columns[1].calculatedColumnFormula, `${source}$H$9*2`);
    assert.equal(rows[0][1].formula, `${source}$H$9*2`);
    // A later commit writes the moved formulas.
    target.getTable(name).addRow(['c', 3]);
    target.getTable(name).commit();
    assert.deepEqual(texts(target, 'B3', 'B4', 'B6'), [
      `${source}$H$9*2`,
      `${source}$H$9*2`,
      `SUM(${source}$H$5:$H$10)`,
    ]);
  }
  const copy = (await reload(workbook)).getWorksheet('Other').getTable('Second').model;
  assert.equal(copy.columns[1].totalsRowFormula, 'SUM(Data!$H$5:$H$10)');
  assert.equal(copy.columns[1].calculatedColumnFormula, 'Data!$H$9*2');
});

test('an edit that fails changes no sheet', () => {
  const [workbook, sheet, other] = book('Data', 'Other');
  const long = Array(1364).fill('A99+1').join('+') + '+123456';
  assert.ok(long.length <= 8192);
  other.getCell('A1').value = { formula: 'Data!A99' };
  sheet.getCell('A1').value = { formula: long };
  sheet.getCell('A2').value = 'kept';
  const before = JSON.stringify(workbook.model);
  assert.throws(() => sheet.insertRow(2, []), RangeError);
  assert.equal(JSON.stringify(workbook.model), before);
  sheet.getCell('A1').value = null;
  sheet.insertRow(2, []);
  assert.equal(other.getCell('A1').formula, 'Data!A100');
});

test('an edit cannot start while another sheet reads its inserted rows', () => {
  const [, sheet, other] = book('Data', 'Other');
  sheet.getCell('A9').value = 1;
  const row = [];
  Object.defineProperty(row, 0, { enumerable: true, get: () => other.insertRow(1, []) });
  assert.throws(() => sheet.insertRow(1, row), /while a row edit reads its values/);
});

test('a value assigned while the inserted rows are read is kept', () => {
  const [, sheet, other] = book('Data', 'Other');
  other.getCell('A1').value = { formula: 'Data!A5' };
  sheet.getCell('A1').value = { formula: 'A5' };
  const row = [];
  Object.defineProperty(row, 0, {
    enumerable: true,
    get() {
      other.getCell('A1').value = 'new';
      sheet.getCell('A1').value = 'new';
      return 1;
    },
  });
  sheet.insertRow(3, row);
  assert.deepEqual([other.getCell('A1').value, sheet.getCell('A1').value], ['new', 'new']);
});

test('a sheet that left the workbook only moves its own references', () => {
  const [workbook, sheet, other] = book('Data', 'Other');
  sheet.getCell('A1').value = { formula: 'A5+Data!A5' };
  other.getCell('A1').value = { formula: 'Data!A5' };
  workbook.removeWorksheet('Data');
  sheet.insertRow(3, []);
  assert.equal(sheet.getCell('A1').formula, 'A6+Data!A5');
  assert.equal(other.getCell('A1').formula, 'Data!A5');
});

test('an edit of one row leaves references alone', () => {
  const [, sheet] = book('Data');
  sheet.getCell('A1').value = { formula: 'C2' };
  sheet.getCell('C2').value = 1;
  sheet.getRow(2).splice(2, 0, 'x');
  assert.equal(sheet.getCell('A1').formula, 'C2');
});

test('formulas of names follow in both scopes', async () => {
  const [source, , other] = book('Data', 'Other');
  const model = source.model;
  model.definedNameFormulas = [{ name: 'Total', formula: 'SUM(Data!$A$2:$A$9)*Data!$B$5+A5' }];
  model.worksheets[1].definedNameFormulas = [
    { name: 'Local', formula: '-Data!$B$5+Other!$B$5', comment: 'kept' },
  ];
  assert.equal(other.name, 'Other');
  const workbook = new Workbook();
  workbook.adjustReferences = true;
  workbook.model = model;
  const sheet = workbook.getWorksheet('Data');
  const formulas = (from) => [
    from.model.definedNameFormulas[0].formula,
    from.getWorksheet('Other').model.definedNameFormulas[0],
  ];
  sheet.insertRow(3, []);
  const moved = [
    'SUM(Data!$A$2:$A$10)*Data!$B$6+A5',
    { name: 'Local', formula: '-Data!$B$6+Other!$B$5', comment: 'kept' },
  ];
  assert.deepEqual(formulas(workbook), moved);
  assert.deepEqual(formulas(await reload(workbook)), moved);
  sheet.spliceRows(6, 1);
  assert.equal(formulas(workbook)[0], 'SUM(Data!$A$2:$A$9)*Data!#REF!+A5');
  // A model with a lost reference is still a valid model.
  const copy = new Workbook();
  copy.model = workbook.model;
  assert.deepEqual(formulas(copy), formulas(workbook));
});
