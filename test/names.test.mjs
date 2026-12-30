import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook, stream } from '@thegu/excelts';
import { Range } from '../lib/core/dimensions.js';
import { strFromU8, unzipSync } from 'fflate';

test('cell names compose into ranges and track worksheet identity', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Orders');
  for (const key of ['B2', 'B3', 'C2', 'C3']) sheet.getCell(key).name = 'Totals';
  const cell = sheet.getCell('B2');
  cell.addName('Rate');
  assert.equal(cell.name, 'Totals');
  assert.deepEqual(cell.names, ['Totals', 'Rate']);
  assert.deepEqual(book.definedNames.getRanges('Totals'), {
    name: 'Totals',
    ranges: ['Orders!$B$2:$C$3'],
  });
  sheet.name = "Jan, O'Brien";
  assert.deepEqual(book.definedNames.getRanges('Rate').ranges, ["'Jan, O''Brien'!$B$2"]);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const b2 = copy.getWorksheet().getCell('B2');
  assert.deepEqual(b2.names, ['Totals', 'Rate']);
  b2.removeName('Totals');
  assert.deepEqual(b2.names, ['Rate']);
  assert.deepEqual(copy.getWorksheet().getCell('B3').names, ['Totals']);
  b2.names = ['Cost', 'Tax'];
  assert.deepEqual(b2.names, ['Cost', 'Tax']);
  b2.removeAllNames();
  assert.deepEqual(b2.names, []);
  book.removeWorksheet(sheet.id);
  book.addWorksheet(sheet.name);
  assert.deepEqual(book.definedNames.model, []);
  assert.throws(() => cell.addName('Stale'));
});
test('name model replacement validates fully and sparse range removal leaves surrounding cells', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  book.definedNames.model = [{ name: 'Region', ranges: ['Data!$A$1:$C$1048576'] }];
  book.definedNames.remove('Data!B2', 'Region');
  const prior = book.definedNames.model;
  assert.throws(() => {
    book.definedNames.model = [{ name: 'Bad', ranges: ['Data!$J$0'] }];
  });
  assert.deepEqual(book.definedNames.model, prior);
  assert.equal(sheet.rowCount, 0);
  assert.deepEqual(book.definedNames.getNames('Data!C1048576'), ['Region']);
  assert.deepEqual(book.definedNames.getNames('Data!B2'), []);
  const bytes = await book.xlsx.writeBuffer();
  await assert.rejects(book.xlsx.load(bytes, { limits: { maxDefinedRanges: 1 } }), {
    code: 'LIMIT',
    limit: 'maxDefinedRanges',
  });
  assert.equal(book.getWorksheet(), sheet);
  const copy = await new Workbook().xlsx.load(bytes, { limits: { maxCells: 1 } });
  assert.deepEqual(copy.definedNames.model, prior);
  assert.equal(copy.getWorksheet().rowCount, 0);
});

test('qualified named corners stay sparse and validate both endpoints before replacement', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet("O'Brien");
  const names = book.definedNames;
  names.model = [{ name: 'Grid', ranges: ["'O''Brien'!$XFD$1048576:$A$1"] }];
  names.add("'O''Brien'!B6:D3", 'Inputs');
  const expected = [
    { name: 'Grid', ranges: ["'O''Brien'!$A$1:$XFD$1048576"] },
    { name: 'Inputs', ranges: ["'O''Brien'!$B$3:$D$6"] },
  ];
  assert.deepEqual(names.model, expected);
  for (const ref of ['XFE2:A1', 'B1048577:A1', 'B2:A1:A2', 'B2:']) {
    assert.throws(() => {
      names.model = [{ name: 'Grid', ranges: ["'O''Brien'!" + ref] }];
    }, RangeError);
    assert.deepEqual(names.model, expected);
  }
  assert.throws(() =>
    names.addEx({ sheetName: "O'Brien", top: 6, left: 4, bottom: 3, right: 2 }, 'Inputs'),
  );
  assert.equal(sheet.rowCount, 0);
  const bytes = await book.xlsx.writeBuffer();
  const copy = await new Workbook().xlsx.load(bytes, {
    limits: { maxCells: 1, maxDefinedRanges: 2 },
  });
  assert.deepEqual(copy.definedNames.model, expected);
  assert.deepEqual(copy.definedNames.getNames("'O''Brien'!C5"), ['Grid', 'Inputs']);
  assert.equal(copy.getWorksheet().rowCount, 0);
});

test('print selections normalize each rectangular area without changing the live setting', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Print');
  const input = 'D6:B3&&$F$9:$H$7';
  sheet.pageSetup.printArea = input;
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(sheet.pageSetup.printArea, input);
  assert.equal(copy.getWorksheet().pageSetup.printArea, 'B3:D6&&F7:H9');
});

test('user names and print names share one workbook part', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Main', { pageSetup: { printArea: 'A1:C5' } });
  book.definedNames.add('Main!A1:B2', 'Inputs');
  const visits = [];
  book.definedNames.forEach((name, cell) => visits.push([name, cell.address]));
  assert.deepEqual(visits, [
    ['Inputs', 'A1'],
    ['Inputs', 'B1'],
    ['Inputs', 'A2'],
    ['Inputs', 'B2'],
  ]);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(copy.getWorksheet().pageSetup.printArea, 'A1:C5');
  assert.deepEqual(copy.getWorksheet().getCell('B2').names, ['Inputs']);
});

test('omitted names follow the one-argument ExcelJS API without relaxing model validation', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Input');
  const names = book.definedNames;
  names.add('Input!A1');
  names.add('Input!A2', undefined);
  assert.deepEqual(sheet.getCell('A1').names, ['undefined']);
  const before = [{ name: 'undefined', ranges: ['Input!$A$1:$A$2'] }];
  assert.deepEqual(names.model, before);
  assert.throws(() => names.addEx('Input!A3', undefined), /Invalid defined name/);
  assert.throws(() => {
    names.model = [{ ranges: ['Input!A3'] }];
  }, /Invalid defined name/);
  assert.deepEqual(names.model, before);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(copy.definedNames.model, before);
});

test('stepped names grow downward first regardless of the order or overlap of additions', () => {
  const book = new Workbook();
  book.addWorksheet('Data');
  const names = book.definedNames;
  for (const steps of [
    ['A1:C1', 'A2:B2', 'A3'],
    ['C1', 'B2', 'B1', 'A3', 'A1', 'A2'],
    ['A1:B2', 'A1:A3', 'A1:C1'],
  ]) {
    names.model = [{ name: 'Steps', ranges: steps.map((ref) => 'Data!' + ref) }];
    const matrix = names.getMatrix('Steps');
    const before = matrix.map((point) => point.address);
    const ranges = ['Data!$A$1:$A$3', 'Data!$B$1:$B$2', 'Data!$C$1'];
    assert.deepEqual(names.getRanges('Other', matrix), { name: 'Other', ranges });
    assert.deepEqual(names.model, [{ name: 'Steps', ranges }]);
    assert.deepEqual(
      matrix.map((point) => point.address),
      before,
    );
  }
});

test('a missing interior point splits a full worksheet without allocating worksheet cells', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const names = book.definedNames;
  names.add('Data!A1:XFD1048576', 'AllButOne');
  names.remove('Data!B2', 'AllButOne');
  const ranges = [
    'Data!$A$1:$A$1048576',
    'Data!$B$1:$XFD$1',
    'Data!$C$2:$XFD$1048576',
    'Data!$B$3:$B$1048576',
  ];
  assert.deepEqual(names.getRanges('AllButOne').ranges, ranges);
  assert.equal(sheet.rowCount, 0);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer(), {
    limits: { maxCells: 1, maxDefinedRanges: 4 },
  });
  assert.deepEqual(copy.definedNames.model, [{ name: 'AllButOne', ranges }]);
  assert.deepEqual(copy.definedNames.getNames('Data!B2'), []);
  assert.deepEqual(copy.definedNames.getNames('Data!XFD1048576'), ['AllButOne']);
  assert.equal(copy.getWorksheet().rowCount, 0);
});

test('model assignment keeps empty registration order and replaces earlier ranges for a repeated name', async () => {
  const book = new Workbook();
  book.addWorksheet('Data');
  const n = book.definedNames;
  n.model = [
    { name: 'Empty', ranges: [] },
    { name: 'Values', ranges: ['Data!$B$1'] },
    { name: 'Other', ranges: ['Data!$D$4'] },
    { name: 'Values', ranges: ['Data!$C$4'] },
    { name: 'Cleared', ranges: ['Data!$A$1'] },
    { name: 'Cleared', ranges: [] },
  ];
  assert.deepEqual(Object.keys(n.matrixMap), ['Empty', 'Values', 'Other', 'Cleared']);
  assert.deepEqual(Object.keys(n.matrixMap.Cleared.sheets), []);
  assert.deepEqual(n.model, [
    { name: 'Values', ranges: ['Data!$C$4'] },
    { name: 'Other', ranges: ['Data!$D$4'] },
  ]);
  n.add('Data!C4', 'Empty');
  assert.deepEqual(n.getNames('Data!C4'), ['Empty', 'Values']);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(copy.definedNames.model, n.model);
  assert.deepEqual(Object.keys(copy.definedNames.matrixMap), ['Empty', 'Values', 'Other']);
});

test('failed model assignment leaves the registry, sparse addresses and template untouched', () => {
  const book = new Workbook();
  book.addWorksheet('Data');
  const n = book.definedNames;
  const registry = n.matrixMap;
  const m = n.getMatrix('Values');
  m.template = { tag: true };
  const point = m.getCell('Data!A1');
  for (const bad of [
    { name: 'bad name', ranges: [] },
    { name: 'Later', ranges: ['A1'] },
    { name: 'Broken', ranges: 'Data!C3' },
  ]) {
    assert.throws(() => {
      n.model = [{ name: 'Values', ranges: ['Data!B2'] }, bad];
    });
    assert.equal(n.matrixMap, registry);
    assert.equal(n.getMatrix('Values'), m);
    assert.equal(m.findCell('Data!A1'), point);
    assert.equal(point.tag, true);
  }
});

test('replacing a model during a walk keeps the current iterator on its original registry', () => {
  const book = new Workbook();
  book.addWorksheet('Data');
  const n = book.definedNames;
  n.add('Data!A1:B1', 'First');
  n.add('Data!C1', 'Second');
  const old = n.matrixMap;
  const seen = [];
  n.forEach((name, p) => {
    seen.push(name + ' ' + p.address);
    if (p.address === 'A1') n.model = [{ name: 'First', ranges: ['Data!$D$4'] }];
  });
  assert.deepEqual(seen, ['First A1', 'First B1', 'Second C1']);
  old.First.addCell('Data!E2');
  assert.deepEqual(n.getRanges('Alias', old.First), {
    name: 'Alias',
    ranges: ['Data!$A$1:$B$1', 'Data!$E$2'],
  });
  assert.deepEqual(n.getRanges('First').ranges, ['Data!$D$4']);
  assert.deepEqual(Object.keys(old), ['First', 'Second']);
});

test('a name may precede its worksheet and then follows its edits', async () => {
  const book = new Workbook();
  const names = book.definedNames;
  names.add('data!$A$1:$A$3', 'list');
  names.model = [...names.model, { name: 'Head', ranges: ["'Data'!$B$1"], hidden: true }];
  assert.deepEqual(names.model, [
    { name: 'list', ranges: ['data!$A$1:$A$3'] },
    { name: 'Head', ranges: ['data!$B$1'], hidden: true },
  ]);
  assert.deepEqual(names.getNames('DATA!A2'), ['list']);
  names.add('Data!$A$4', 'list');
  names.add('Data!C1', 'Dropped');
  names.remove('Data!C1', 'Dropped');
  const sheet = book.addWorksheet('Data');
  assert.deepEqual(sheet.getCell('B1').names, ['Head']);
  sheet.name = 'Inputs';
  sheet.spliceRows(1, 0, ['new']);
  assert.deepEqual(names.model, [
    { name: 'list', ranges: ['Inputs!$A$2:$A$5'] },
    { name: 'Head', ranges: ['Inputs!$B$2'], hidden: true },
  ]);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(copy.definedNames.model, names.model);
  book.removeWorksheet(sheet.id);
  book.addWorksheet('Inputs');
  assert.deepEqual(names.model, []);
});

test('a waiting name binds when a renamed or imported worksheet takes its name', async () => {
  const source = new Workbook();
  source.definedNames.add('Data!A1:B2', 'Region');
  const book = new Workbook();
  book.definedNames.model = source.definedNames.model;
  const sheet = book.addWorksheet();
  sheet.name = 'Data';
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(copy.definedNames.model, [{ name: 'Region', ranges: ['Data!$A$1:$B$2'] }]);
  sheet.name = 'Moved';
  assert.deepEqual(book.definedNames.model, [{ name: 'Region', ranges: ['Moved!$A$1:$B$2'] }]);
  const restored = new Workbook();
  restored.model = source.model;
  restored.addWorksheet('Data');
  assert.deepEqual(restored.definedNames.getNames('Data!B2'), ['Region']);
});

test('a name whose worksheet never appears is refused before anything is written', async () => {
  const book = new Workbook();
  book.addWorksheet('Other');
  book.definedNames.add('Data!A1', 'list');
  await assert.rejects(book.xlsx.writeBuffer(), /list.*missing worksheet.*Data/);
  book.definedNames.remove('Data!A1', 'list');
  await book.xlsx.writeBuffer();
  const writer = new stream.xlsx.WorkbookWriter({});
  writer.definedNames.add('Data!A1', 'list');
  writer.addWorksheet('Other');
  await assert.rejects(writer.commit(), /list.*missing worksheet.*Data/);
  const later = new stream.xlsx.WorkbookWriter({});
  later.definedNames.add('Data!A1', 'list');
  later.addWorksheet('Data').addRow([1]).commit();
  await later.commit();
  const copy = await new Workbook().xlsx.load(later.stream.read());
  assert.deepEqual(copy.definedNames.model, [{ name: 'list', ranges: ['Data!$A$1'] }]);
});

test('names on whole rows and columns survive files, edits and add', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('S');
  book.addWorksheet('My data');
  sheet.addRow([1, 2, 3]);
  book.definedNames.add('S!$15:$15', 'row');
  book.definedNames.add('S!$A:$C', 'columns');
  book.definedNames.add("'My data'!2:3", 'rows');
  const expected = [
    { name: 'row', ranges: ['S!$15:$15'] },
    { name: 'columns', ranges: ['S!$A:$C'] },
    { name: 'rows', ranges: ["'My data'!$2:$3"] },
  ];
  assert.deepEqual(book.definedNames.model, expected);
  const bytes = await book.xlsx.writeBuffer();
  const loaded = await new Workbook().xlsx.load(bytes);
  assert.deepEqual(loaded.definedNames.model, expected);
  assert.equal(loaded.getWorksheet('S').rowCount, 1);
  const data = loaded.getWorksheet('S');
  data.insertRow(1, [0]);
  data.spliceColumns(2, 1);
  assert.deepEqual(loaded.definedNames.getRanges('columns').ranges, ['S!$A:$B']);
  assert.deepEqual(loaded.definedNames.getRanges('row').ranges, ['S!$16:$16']);
});

test('sheet names that read as numbers or cells are quoted in references', async () => {
  const quoted = ['2024', '1st', 'A1', 'xfd1048576', 'R1C1', 'R2_total', 'C5', 'rc', 'r'];
  const plain = ['Data', 'XFE1', 'A0', 'x_1', 'R0', 'ABCD1', 'Sheet1'];
  const book = new Workbook();
  for (const [i, name] of [...quoted, ...plain].entries()) {
    const sheet = book.addWorksheet(name);
    sheet.getCell('B2').value = 7;
    sheet.pageSetup.printArea = 'A1:B2';
    book.definedNames.add(`${name}!$B$2`, `n_${i}`);
  }
  const reference = (name) => (quoted.includes(name) ? `'${name}'` : name);
  const names = [...quoted, ...plain];
  const xml = strFromU8(unzipSync(await book.xlsx.writeBuffer())['xl/workbook.xml']);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  for (const [i, name] of names.entries()) {
    assert.deepEqual(copy.definedNames.getRanges(`n_${i}`).ranges, [`${reference(name)}!$B$2`]);
    assert.ok(
      xml.includes(`>${reference(name).replaceAll("'", '&apos;')}!$B$2<`) ||
        xml.includes(`>${reference(name)}!$B$2<`),
      name,
    );
    assert.equal(copy.getWorksheet(name).pageSetup.printArea, 'A1:B2');
    const range = new Range(1, 1, 2, 2, name);
    // Range strings quote underscores, as ExcelJS does.
    assert.equal(range.range, name === 'x_1' ? "'x_1'!A1:B2" : `${reference(name)}!A1:B2`);
  }
});
