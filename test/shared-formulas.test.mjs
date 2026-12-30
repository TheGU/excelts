import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook, FormulaType, ValueType } from '@thegu/excelts';
import { strFromU8, unzipSync, zipSync, strToU8 } from 'fflate';

test('explicit expressions on shared records take priority over the link', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const expression = { sharedFormula: 'B1', formula: 'Z2+9', result: 11 };
  const cell = sheet.getCell('B2');
  cell.value = expression;
  assert.deepEqual(cell.value, expression);
  assert.equal(cell.formula, 'Z2+9');
  assert.equal(cell.formulaType, FormulaType.Master);
  assert.equal(cell.model.sharedFormula, 'B1');
  assert.equal(cell.model.formula, 'Z2+9');
  const clone = new Workbook();
  clone.model = book.model;
  const restored = clone.getWorksheet().getCell('B2');
  assert.deepEqual(restored.value, expression);
  const again = await new Workbook().xlsx.load(await clone.xlsx.writeBuffer());
  assert.deepEqual(again.getWorksheet().getCell('B2').value, { formula: 'Z2+9', result: 11 });
  // The link is metadata. Moving the expression alone needs no previous master.
  sheet.spliceRows(2, 0, []);
  assert.equal(sheet.getCell('B3').formula, 'Z2+9');
  assert.equal(sheet.getCell('B3').value.sharedFormula, 'B1');
});

test('an explicit expression can start an inferred group of its own', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  sheet.getCell('B2').value = { sharedFormula: 'B1', formula: 'Z2+9', result: 11 };
  sheet.getCell('B3').value = { sharedFormula: 'B2', result: 12 };
  assert.equal(sheet.getCell('B3').formula, 'Z3+9');
  const again = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  assert.deepEqual(again.getCell('B2').value, {
    formula: 'Z2+9',
    shareType: 'shared',
    ref: 'B2:B3',
    result: 11,
  });
  assert.deepEqual(again.getCell('B3').value, { sharedFormula: 'B2', result: 12 });
  assert.equal(again.getCell('B3').formula, 'Z3+9');
});

test('explicit shared expressions retain assignment and model guards', () => {
  const sheet = new Workbook().addWorksheet();
  const cell = sheet.getCell('B2');
  cell.value = { sharedFormula: 'B1', formula: 'Z2+9', result: 11 };
  const original = cell.model;
  for (const patch of [
    { formula: '==SUM(A1)' },
    { formula: 'x'.repeat(8193) },
    { formula: true },
    { sharedFormula: 'A1:B2' },
    { sharedFormula: 'A0' },
    { result: Infinity },
    { shareType: 'array', ref: 'B2:B3' },
  ]) {
    assert.throws(() => {
      cell.value = { ...cell.value, ...patch };
    });
    assert.throws(() => {
      cell.model = { ...original, ...patch };
    });
    assert.deepEqual(cell.model, original);
  }
  for (const extra of [
    { error: '#N/A' },
    { hyperlink: '#Sheet!A1', text: 'Hi' },
    { sharedString: 1 },
    { richText: [] },
  ]) {
    assert.throws(() => {
      cell.value = { ...cell.value, ...extra };
    });
    assert.deepEqual(cell.model, original);
  }
});

test('explicit null is a model result until a value copy or XLSX reload', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const cell = sheet.getCell('A1');
  cell.value = { formula: 'X1', result: null };
  assert.equal(cell.type, ValueType.Formula);
  assert.equal(cell.effectiveType, ValueType.Null);
  assert.equal(cell.text, '');
  assert.equal(cell.result, null);
  assert.equal(cell.model.result, null);
  assert.deepEqual(cell.value, { formula: 'X1' });
  assert.equal(sheet.getCell('B1').value, null);
  assert.equal(sheet.getCell('B1').result, undefined);
  const copy = new Workbook();
  copy.model = book.model;
  const copied = copy.getWorksheet();
  assert.equal(copied.getCell('A1').result, null);
  copied.duplicateRow(1, 1, true);
  assert.equal(copied.getCell('A1').result, null);
  assert.equal(copied.getCell('A2').formula, 'X1');
  assert.equal(copied.getCell('A2').result, undefined);
  copied.spliceRows(1, 0, ['Heading']);
  assert.equal(copied.getCell('A2').formula, 'X1');
  assert.equal(copied.getCell('A2').result, undefined);
  const bytes = await book.xlsx.writeBuffer();
  const xml = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
  assert.match(xml, /<f>X1<\/f><\/c>/);
  const reloaded = await new Workbook().xlsx.load(bytes);
  assert.equal(reloaded.getWorksheet().getCell('A1').formula, 'X1');
  assert.equal(reloaded.getWorksheet().getCell('A1').result, undefined);
  assert.equal(cell.result, null);
});

test('shared and array fills distinguish null, absent and falsy results', async () => {
  for (const mode of ['shared', 'array']) {
    const book = new Workbook();
    const sheet = book.addWorksheet();
    sheet.fillFormula(
      'A1:B2',
      'X1',
      [
        [null, null],
        [0, false],
      ],
      mode,
    );
    sheet.fillFormula('D1:D2', 'X1', () => null, mode);
    for (const address of ['A1', 'D1', ...(mode === 'shared' ? ['B1', 'D2'] : [])]) {
      const cell = sheet.getCell(address);
      assert.equal(cell.result, null);
      assert.equal(cell.model.result, null);
      assert.equal(Object.hasOwn(cell.value, 'result'), false);
    }
    if (mode === 'array') assert.equal(sheet.getCell('B1').value, null);
    for (const [address, result] of [
      ['A2', 0],
      ['B2', false],
    ]) {
      const cell = sheet.getCell(address);
      assert.equal(mode === 'shared' ? cell.result : cell.value, result);
    }
    const fresh = sheet.getCell('A1').model;
    for (const invalid of [Infinity, {}, { formula: '1' }, { error: 'bad' }]) {
      assert.throws(() => {
        sheet.getCell('A1').value = { formula: 'Y1', result: invalid };
      });
      assert.deepEqual(sheet.getCell('A1').model, fresh);
    }
    const again = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
    assert.equal(again.getCell('A1').result, undefined);
    assert.equal(again.getCell('B1').result, undefined);
    assert.equal(again.getCell('A2')[mode === 'shared' ? 'result' : 'value'], 0);
    assert.equal(again.getCell('B2')[mode === 'shared' ? 'result' : 'value'], false);
  }
});

test('table totals retain null caches in the model and export an uncached formula', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const table = sheet.addTable({
    name: 'Totals',
    ref: 'A1',
    totalsRow: true,
    columns: [{ name: 'Name' }, { name: 'Value', totalsRowFunction: 'sum', totalsRowResult: null }],
    rows: [['One', 1]],
  });
  assert.equal(table.getColumn(1).totalsRowResult, null);
  assert.equal(sheet.getCell('B3').result, null);
  const copy = new Workbook();
  copy.model = book.model;
  assert.equal(copy.getWorksheet().getCell('B3').result, null);
  const reloaded = (await new Workbook().xlsx.load(await copy.xlsx.writeBuffer())).getWorksheet();
  assert.equal(reloaded.getCell('B3').formula, 'SUBTOTAL(109,Totals[Value])');
  assert.equal(reloaded.getCell('B3').result, undefined);
});

test('shared formula followers shift relative references and retain individual cached results', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet();
  sheet.fillFormula('B2:C3', 'A1+$A1+A$1+$A$1', [
    [1, 2],
    [3, 4],
  ]);
  const master = sheet.getCell('B2');
  assert.deepEqual(master.value, {
    formula: 'A1+$A1+A$1+$A$1',
    ref: 'B2:C3',
    shareType: 'shared',
    result: 1,
  });
  assert.equal(master.formulaType, FormulaType.Master);
  const follower = sheet.getCell('C3');
  assert.equal(follower.formulaType, FormulaType.Shared);
  assert.equal(follower.type, ValueType.Formula);
  assert.equal(follower.formula, 'B2+$A2+B$1+$A$1');
  assert.deepEqual(follower.value, { sharedFormula: 'B2', result: 4 });
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(copy.getWorksheet().getCell('C3').formula, follower.formula);
  assert.deepEqual(copy.getWorksheet().getCell('B2').value, master.value);
});
test('array formula caches remain scalar and callbacks use worksheet coordinates', async () => {
  const w = new Workbook(),
    s = w.addWorksheet();
  s.fillFormula({ top: 2, left: 2, bottom: 3, right: 3 }, 'A1:B2*2', (r, c) => r * 10 + c, 'array');
  const copy = (await new Workbook().xlsx.load(await w.xlsx.writeBuffer())).getWorksheet();
  assert.deepEqual(copy.getCell('B2').value, {
    formula: 'A1:B2*2',
    result: 22,
    shareType: 'array',
    ref: 'B2:C3',
  });
  assert.equal(copy.getCell('C3').value, 33);
  assert.equal(copy.getCell('C3').formula, undefined);
});
test('manually linked formulas infer the range and preserve zero, false, error and date caches', async () => {
  const w = new Workbook(),
    s = w.addWorksheet();
  s.getCell('B2').value = { formula: 'A2', result: 0 };
  for (const [i, result] of [false, { error: '#N/A' }, new Date('2025-01-01Z')].entries())
    s.getCell(3 + i, 2).value = { sharedFormula: '$B$2', result };
  const copy = (await new Workbook().xlsx.load(await w.xlsx.writeBuffer())).getWorksheet();
  assert.equal(copy.getCell('B2').value.ref, 'B2:B5');
  for (let i = 2; i <= 5; i++) {
    assert.equal(copy.getCell(i, 2).formula, 'A' + i);
    assert.deepEqual(copy.getCell(i, 2).result, s.getCell(i, 2).result);
  }
});
test('bad masters and invalid fills cannot publish partial changes', async () => {
  const w = new Workbook(),
    s = w.addWorksheet();
  s.getCell('A1').value = 'prior';
  assert.throws(() => s.fillFormula('A1:B2', '1', [1, 2, 3, Infinity]));
  assert.equal(s.getCell('A1').value, 'prior');
  s.fillFormula('A1:B2', '1', [1, 2, 3, 4]);
  const files = unzipSync(await w.xlsx.writeBuffer());
  const path = 'xl/worksheets/sheet1.xml';
  files[path] = strToU8(strFromU8(files[path]).replace(/si="0"\/>/, 'si="999"/>'));
  // A follower without a master has no expression. Its value stays, as in ExcelJS.
  const loaded = (await new Workbook().xlsx.load(zipSync(files))).getWorksheet();
  assert.equal(loaded.getCell('B1').value, 2);
  assert.deepEqual(loaded.getCell('A2').value, { sharedFormula: 'A1', result: 3 });
  s.getCell('A1').value = null;
  await assert.rejects(w.xlsx.writeBuffer(), /shared formula/i);
});

test('group identifiers are local to a sheet and chains cannot recurse', async () => {
  const book = new Workbook();
  for (const name of ['One', 'Two']) {
    const sheet = book.addWorksheet(name);
    sheet.fillFormula('B2:C3', name === 'One' ? 'A1' : '$A1', [0, false, 2, '']);
    sheet.fillFormula('F2:F3', 'B1');
    assert.equal(sheet.getCell('C3').result, '');
    assert.equal(sheet.getCell('F3').result, undefined);
  }
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(copy.getWorksheet('One').getCell('C3').formula, 'B2');
  const sheet = copy.getWorksheet('Two');
  assert.equal(sheet.getCell('C3').formula, '$A2');
  assert.equal(sheet.getCell('F3').formula, 'B2');
  assert.equal(sheet.getCell('C3').result, '');
  sheet.getCell('D4').value = { sharedFormula: 'B2' };
  await assert.rejects(copy.xlsx.writeBuffer(), /outside/);
  sheet.getCell('D4').value = { sharedFormula: 'E4' };
  sheet.getCell('E4').value = { sharedFormula: 'D4' };
  assert.equal(sheet.getCell('D4').formula, undefined);
  await assert.rejects(copy.xlsx.writeBuffer(), /shared formula/i);
});

test('shared formula axes and 3D sheet spans survive reload with their caches', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Report');
  book.addWorksheet('A1');
  book.addWorksheet('B2');
  const master = 'SUM(A1:B2!C3,$A:B,$1:2)';
  sheet.fillFormula('D4:E5', master, [1, 2, 3, 4]);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  for (const target of [sheet, copy.getWorksheet('Report')]) {
    assert.equal(target.getCell('D4').formula, master);
    assert.equal(target.getCell('E5').formula, 'SUM(A1:B2!D4,$A:C,$1:3)');
    assert.deepEqual(target.getCell('E5').value, { sharedFormula: 'D4', result: 4 });
  }
});

test('literal brackets in table headers survive shared formula storage and reload', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet('Cases');
  sheet.addTable({
    name: 'Costs',
    ref: 'A1',
    columns: [{ name: 'Cost [ Q1' }, { name: 'Cost ] Q2' }],
    rows: [[1, 2]],
  });
  const master = "SUM(Costs[Cost '[ Q1],C1,Costs[Cost '] Q2],D1)";
  sheet.fillFormula('G8:H9', master, [1, 2, 3, 4]);
  const bytes = await book.xlsx.writeBuffer();
  assert.ok(strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']).includes(master));
  const loaded = await new Workbook().xlsx.load(bytes);
  for (const target of [sheet, loaded.getWorksheet()]) {
    assert.equal(target.getCell('G8').formula, master);
    assert.deepEqual(target.getCell('H9').value, { sharedFormula: 'G8', result: 4 });
    assert.equal(target.getCell('H9').formula, "SUM(Costs[Cost '[ Q1],D2,Costs[Cost '] Q2],E2)");
  }
});

test('shared followers preserve named cells containing A1 across XLSX reload', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Report');
  const names = ['𐐀A1', 'A1𐐀', 'A1\u0301', 'e\u0301A1'];
  names.forEach((name, index) => {
    const cell = sheet.getCell(5, index + 1);
    cell.name = name;
    cell.value = index + 1;
  });
  sheet.fillFormula('B2:C3', 'SUM(𐐀A1,A1𐐀,A1\u0301,e\u0301A1,A1)', [1, 2, 3, 4]);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  for (const target of [sheet, copy.getWorksheet()]) {
    assert.equal(target.getCell('C3').formula, 'SUM(𐐀A1,A1𐐀,A1\u0301,e\u0301A1,B2)');
    assert.equal(target.getCell('C3').result, 4);
    names.forEach((name, i) => assert.equal(target.getCell(5, i + 1).name, name));
  }
});

test('fill callbacks see the current handle and the preceding cached result in row order', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  sheet.getCell('C2').value = 'old';
  const seen = [];
  sheet.fillFormula('B2:C3', 'A2+1', (row, col) => {
    const current = sheet.findRow(row)?.findCell(col);
    seen.push([current?.address, current?.value]);
    const previous =
      col === 2 ? sheet.findRow(row - 1)?.findCell(3) : sheet.findRow(row).findCell(2);
    return (previous?.result ?? 0) + 1;
  });
  assert.deepEqual(seen, [
    ['B2', null],
    ['C2', 'old'],
    ['B3', null],
    ['C3', null],
  ]);
  const copy = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  for (const grid of [sheet, copy]) {
    assert.deepEqual(
      ['B2', 'C2', 'B3', 'C3'].map((key) => grid.getCell(key).result),
      [1, 2, 3, 4],
    );
    assert.equal(grid.getCell('C3').formula, 'B3+1');
  }
});

test('failed callback fills restore exact values, remove created gaps and preserve unrelated edits', () => {
  for (const failure of ['throw', 'invalid']) {
    const book = new Workbook();
    const sheet = book.addWorksheet('Data');
    const first = sheet.getCell('B2');
    first.value = { richText: [{ text: 'before' }] };
    const held = first.value;
    const prior = sheet.getCell('C2');
    prior.value = 42;
    prior.note = 'note';
    sheet.getColumn(2).font = { bold: true };
    const seen = [];
    const fill = () =>
      sheet.fillFormula('B2:C4', '1', (row, col) => {
        seen.push([row, col]);
        if (row === 3 && col === 2) sheet.getCell('F3').value = 'outside';
        if (row === 4 && col === 2) {
          if (failure === 'throw') throw new Error('stop');
          return Infinity;
        }
        return 9;
      });
    assert.throws(fill, failure === 'throw' ? /stop/ : TypeError);
    assert.equal(seen.length, 5);
    assert.equal(sheet.getCell('B2'), first);
    assert.equal(first.value, held);
    assert.equal(prior.value, 42);
    assert.equal(prior.note, 'note');
    assert.equal(sheet.findCell(3, 2), undefined);
    assert.equal(sheet.findCell(3, 3), undefined);
    assert.equal(sheet.getCell('F3').value, 'outside');
    assert.equal(sheet.findRow(4), undefined);
    assert.equal(sheet.rowCount, 3);
  }
});

test('a nested array fill can depend on an outer formula and handles its own rollback', () => {
  const sheet = new Workbook().addWorksheet('Data');
  sheet.fillFormula('A1:A2', '1', (r) => {
    if (r === 1) return 5;
    assert.throws(
      () =>
        sheet.fillFormula('D2:D4', '1', (row) => {
          if (row === 4) throw new Error('nested');
          return row;
        }),
      /nested/,
    );
    assert.equal(sheet.findRow(4), undefined);
    sheet.fillFormula(
      'C1:C3',
      'A1:A3',
      (row) => {
        if (row === 1) return sheet.findCell(1, 1)?.result;
        const previous = sheet.findCell(row - 1, 3);
        return (row === 2 ? previous?.result : previous?.value) + 1;
      },
      'array',
    );
    return sheet.getCell('C3').value;
  });
  assert.equal(sheet.getCell('A2').result, 7);
  assert.equal(sheet.getCell('C2').value, 6);
});

test('missing formula result rows fail before either group type changes the grid', () => {
  for (const mode of ['shared', 'array']) {
    for (const results of [[[1, 2]], [[1], , [3]], [[1], null], [[1], 2]]) {
      const sheet = new Workbook().addWorksheet();
      const prior = sheet.getCell('B2');
      prior.value = 'retain';
      assert.throws(() => sheet.fillFormula('B2:C3', 'A1+1', results, mode), TypeError);
      assert.equal(prior.value, 'retain');
      assert.equal(sheet.findCell(2, 3), undefined);
      assert.equal(sheet.findRow(3), undefined);
    }
  }
});

test('short formula rows and lists leave missing caches empty and ignore excess data', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  sheet.fillFormula('B2:C3', 'A1+1', [[1], [3, 4, Infinity], [Infinity]]);
  sheet.fillFormula('E2:F3', 'D1:E2+1', [[5], []], 'array');
  sheet.fillFormula('H2:I3', 'G1+1', [7, 8]);
  const copy = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  for (const grid of [sheet, copy]) {
    assert.deepEqual(
      ['B2', 'C2', 'B3', 'C3'].map((key) => grid.getCell(key).result),
      [1, undefined, 3, 4],
    );
    assert.equal(grid.getCell('E2').result, 5);
    assert.deepEqual(
      ['F2', 'E3', 'F3'].map((key) => grid.getCell(key).value),
      [null, null, null],
    );
    assert.deepEqual(
      ['H2', 'I2', 'H3', 'I3'].map((key) => grid.getCell(key).result),
      [7, 8, undefined, undefined],
    );
  }
});

test('a callback cannot redirect a fill through a new merge to an unrelated title', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.getCell('A3').value = 'Title';
  assert.throws(
    () =>
      sheet.fillFormula('B2:B3', 'A1+1', (row) => {
        if (row === 3) sheet.mergeCells('A3:B3');
        return row;
      }),
    /merge/i,
  );
  assert.equal(sheet.getCell('A3').value, 'Title');
  assert.equal(sheet.findRow(2), undefined);
  assert.equal(sheet.getCell('B3').master, sheet.getCell('A3'));
});

test('reversed local fill corners normalize before visiting cells and writing formula groups', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const calls = [];
  sheet.fillFormula('$C$5:$A$3', 'B2+1', (row, col) => {
    calls.push([row, col]);
    return calls.length;
  });
  assert.deepEqual(
    calls,
    [3, 4, 5].flatMap((r) => [1, 2, 3].map((c) => [r, c])),
  );
  sheet.fillFormula(
    'F3:D5',
    'A1:C3',
    [
      [1, 2, 3],
      [4, 5, 6],
      [7, 8, 9],
    ],
    'array',
  );
  sheet.getCell('G3').value = { formula: '1', shareType: 'shared', ref: 'H4:G3', result: 1 };
  sheet.getCell('H4').value = { sharedFormula: 'G3', result: 2 };
  const copy = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  for (const s of [sheet, copy]) {
    assert.equal(s.getCell('A3').value.ref, 'A3:C5');
    assert.equal(s.getCell('C5').formula, 'D4+1');
    assert.equal(s.getCell('C5').result, 9);
    assert.equal(s.getCell('D3').value.ref, 'D3:F5');
    assert.equal(s.getCell('F5').value, 9);
    assert.equal(s.getCell('G3').value.ref, 'G3:H4');
  }
  for (const ref of ['Data!B3:A3', 'B3:A3:C2', 'XFE1:A1', 'B1048577:A1'])
    assert.throws(() => sheet.fillFormula(ref, '1'), RangeError);
  sheet.mergeCells('A8:C8');
  assert.throws(() => sheet.fillFormula('D9:B7', '1'), /merge/i);
});

test('XML formula groups start at their master whatever range they declare', async () => {
  const book = new Workbook();
  const s = book.addWorksheet('Data');
  s.fillFormula('B2:C3', 'A1+1', [1, 2, 3, 4]);
  const files = unzipSync(await book.xlsx.writeBuffer());
  const path = 'xl/worksheets/sheet1.xml';
  const xml = strFromU8(files[path]);
  const edit = (ref) => {
    files[path] = strToU8(xml.replace(/(<f [^>]*ref=")B2:C3"/, '$1' + ref + '"'));
    return zipSync(files);
  };
  for (const [ref, used] of [
    ['C3:A1', 'B2:D4'],
    ['C2:B2', 'B2:C3'],
    ['Data!C3:B2', 'B2:C3'],
    ['C3:XFE2', 'B2:C3'],
  ]) {
    const sheet = (await new Workbook().xlsx.load(edit(ref))).getWorksheet();
    assert.equal(sheet.getCell('B2').value.ref, used);
    for (const [address, formula, result] of [
      ['C2', 'B1+1', 2],
      ['B3', 'A2+1', 3],
      ['C3', 'B2+1', 4],
    ]) {
      assert.deepEqual(sheet.getCell(address).value, { sharedFormula: 'B2', result });
      assert.equal(sheet.getCell(address).formula, formula);
    }
    await new Workbook().xlsx.load(await sheet.workbook.xlsx.writeBuffer());
  }
  const copied = await new Workbook().xlsx.load(edit('C3:B2'));
  assert.equal(copied.getWorksheet().getCell('B2').value.ref, 'B2:C3');
  assert.equal(copied.getWorksheet().getCell('C3').result, 4);
});

function writtenGroup() {
  const source = new Workbook();
  const sheet = source.addWorksheet('Data');
  sheet.getCell('C3').value = { formula: 'A3+1', result: 0 };
  sheet.getCell('E4').value = { sharedFormula: 'C3', result: false };
  const model = source.model;
  const [masterRow, followerRow] = model.worksheets[0].rows;
  Object.assign(masterRow.cells[0], {
    shareType: 'shared',
    si: 0,
    range: { model: { top: 3, left: 3, bottom: 4, right: 5, sheetName: undefined } },
  });
  followerRow.cells[0].si = 0;
  return model;
}

test('written ExcelJS shared formula models remain editable manual groups after import', async () => {
  const input = writtenGroup();
  const tab = input.worksheets[0];
  const original = structuredClone(input);
  for (const mode of ['cell', 'row', 'worksheet', 'workbook']) {
    const book = new Workbook();
    const sheet = book.addWorksheet('Data');
    if (mode === 'workbook') book.model = input;
    else if (mode === 'worksheet') sheet.model = tab;
    else
      for (const row of tab.rows) {
        if (mode === 'row') sheet.getRow(row.number).model = row;
        else for (const cell of row.cells) sheet.getCell(cell.address).model = cell;
      }
    const copy = book.getWorksheet();
    assert.deepEqual(copy.getCell('C3').value, { formula: 'A3+1', result: 0 });
    assert.equal(copy.getCell('E4').formula, 'C4+1');
    assert.equal(copy.getCell('E4').result, false);
    assert.equal(copy.findCell('D4'), undefined);
    copy.getCell('C5').value = { sharedFormula: 'C3', result: 7 };
    const second = new Workbook();
    second.model = book.model;
    const read = (await new Workbook().xlsx.load(await second.xlsx.writeBuffer())).getWorksheet();
    assert.equal(read.getCell('C3').value.ref, 'C3:E5');
    assert.equal(read.getCell('C3').result, 0);
    assert.equal(read.getCell('E4').result, false);
    assert.equal(read.getCell('C5').formula, 'A5+1');
    assert.equal(read.getCell('C5').result, 7);
    assert.deepEqual(input, original);
  }
});

test('invalid inferred bounds reject atomically and explicit formula refs stay authoritative', () => {
  const book = new Workbook(),
    sheet = book.addWorksheet('Data');
  const held = sheet.getCell('C3');
  held.value = 'held';
  for (const patch of [
    { top: 0 },
    { top: 2 },
    { left: 2 },
    { bottom: 2 },
    { right: 2 },
    { right: 16385 },
    { bottom: 1048577 },
    { top: 3.5 },
    { right: '5' },
    { sheetName: 'Elsewhere' },
  ]) {
    const model = writtenGroup();
    const tab = model.worksheets[0],
      master = tab.rows[0].cells[0];
    Object.assign(master.range.model, patch);
    assert.throws(() => {
      book.model = model;
    });
    assert.throws(() => {
      sheet.model = tab;
    });
    assert.throws(() => {
      held.model = master;
    });
    assert.equal(book.getWorksheet(), sheet);
    assert.equal(sheet.getCell('C3'), held);
    assert.equal(held.value, 'held');
  }
  const master = writtenGroup().worksheets[0].rows[0].cells[0];
  for (const range of [null, {}, { model: null }, undefined]) {
    assert.throws(() => {
      held.model = { ...master, range };
    });
  }
  assert.throws(() => {
    held.model = { ...master, shareType: 'array' };
  });
  assert.throws(() => {
    held.value = { formula: 'A3+1', shareType: 'shared' };
  });
  for (const shareType of ['shared', 'array']) {
    held.model = { ...master, shareType, ref: 'C3:D4' };
    assert.equal(held.value.ref, 'C3:D4');
    assert.equal(held.value.shareType, shareType);
  }
});

test('inferred bounds never expand sparse worksheet models', () => {
  const model = writtenGroup();
  const tab = model.worksheets[0];
  const master = tab.rows[0].cells[0];
  Object.assign(master.range.model, { bottom: 1048576, right: 16384 });
  const book = new Workbook();
  book.model = model;
  assert.equal(book.getWorksheet().rowCount, 4);
  assert.equal(book.getWorksheet().findCell('XFD1048576'), undefined);
  assert.equal(book.getWorksheet().getCell('C3').value.ref, undefined);
});

test('a merge over the master of a shared group leaves the other formulas intact', async () => {
  for (const method of ['mergeCells', 'mergeCellsWithoutStyle']) {
    const book = new Workbook();
    const sheet = book.addWorksheet();
    sheet.getCell('A1').value = { formula: 'D1+1', result: 9 };
    sheet.fillFormula('B1:C3', 'E1*2', [
      [1, 2],
      [3, 4],
      [5, 6],
    ]);
    // A cell inside the merge has no value left. The master of another group stays.
    sheet.fillFormula('G1:G2', 'H1', [7, 8]);
    sheet[method]('A1:B2');
    const check = (tab) => {
      const read = (address) => {
        const { formula, result } = tab.getCell(address);
        return [formula, result];
      };
      assert.deepEqual(read('A1'), ['D1+1', 9]);
      assert.deepEqual(read('C1'), ['F1*2', 2]);
      assert.deepEqual(read('C2'), ['F2*2', 4]);
      assert.deepEqual(read('B3'), ['E3*2', 5]);
      assert.deepEqual(read('G2'), ['H2', 8]);
      assert.equal(tab.getCell('G2').value.sharedFormula, 'G1');
    };
    check(sheet);
    check((await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet());
  }
});

test('a link to a covered cell does not take the formula of the merge', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  sheet.getCell('A1').value = { formula: 'D1+1' };
  sheet.getCell('B1').value = { formula: 'E1*2' };
  sheet.getCell('B2').value = { sharedFormula: 'B1' };
  sheet.mergeCells('A1:B1');
  assert.equal(sheet.getCell('B2').formula, undefined);
  await assert.rejects(book.xlsx.writeBuffer(), /Invalid shared formula master at B2/);
});

test('a fill over the master of a shared group leaves the other cells their formula', async () => {
  const formulas = (sheet, range) => {
    const result = {};
    for (const cell of [...range]) result[cell] = sheet.getCell(cell).formula;
    return result;
  };
  const cells = ['E6', 'F6', 'E7', 'F7', 'E8', 'F8'];
  const old = { E6: 'A6+$B$1', F6: 'B6+$B$1', E7: 'A7+$B$1', F7: 'B7+$B$1' };
  Object.assign(old, { E8: 'A8+$B$1', F8: 'B8+$B$1' });
  const cases = [
    ['E6:E7', { E6: 'X1', E7: 'X2' }],
    ['E6:G7', { E6: 'X1', F6: 'Y1', E7: 'X2', F7: 'Y2' }],
    ['D5:E6', { E6: 'Y2' }],
    ['E6:F8', { E6: 'X1', F6: 'Y1', E7: 'X2', F7: 'Y2', E8: 'X3', F8: 'Y3' }],
    // Without the master the group stays, around the filled cells.
    ['E7:F7', { E7: 'X1', F7: 'Y1' }],
  ];
  for (const [range, filled] of cases)
    for (const mode of ['list', 'callback', 'file']) {
      let book = new Workbook();
      let sheet = book.addWorksheet('Data');
      sheet.fillFormula('E6:F8', 'A6+$B$1', [1, 2, 3, 4, 5, new Date(Date.UTC(2020, 0, 1))]);
      if (mode === 'file') {
        book = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
        sheet = book.getWorksheet();
      }
      const expected = { ...old, ...filled };
      const seen = [];
      sheet.fillFormula(
        range,
        'X1',
        mode === 'callback' ? () => void seen.push(sheet.getCell('E8').formula) : undefined,
      );
      // A callback already reads the former expression outside the range.
      if (seen.length && !filled.E8) assert.deepEqual([...new Set(seen)], [old.E8]);
      assert.deepEqual(formulas(sheet, cells), expected, range + mode);
      if (!filled.F8) assert.equal(sheet.getCell('F8').result.getTime(), Date.UTC(2020, 0, 1));
      const saved = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
      assert.deepEqual(formulas(saved.getWorksheet(), cells), expected, range + mode);
      if (!filled.E8) assert.equal(saved.getWorksheet().getCell('E8').result, 5);
    }
  // An array formula replaces the master in the same way.
  const book = new Workbook();
  const sheet = book.addWorksheet();
  sheet.fillFormula('A1:A3', 'B1');
  sheet.fillFormula('A1:A2', 'C1:C2', [1, 2], 'array');
  assert.deepEqual(formulas(sheet, ['A1', 'A3']), { A1: 'C1:C2', A3: 'B3' });
  await book.xlsx.writeBuffer();
});

test('a refused fill over a shared group keeps the group', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  sheet.fillFormula('A1:A4', 'B1', [1, 2, 3, 4]);
  const before = JSON.stringify(sheet.model);
  assert.throws(() => sheet.fillFormula('A1:A2', 'C1', [1, Infinity]));
  const results = (row) => {
    if (row === 2) throw new Error('stop');
  };
  assert.throws(() => sheet.fillFormula('A1:A2', 'C1', results), /stop/);
  assert.equal(JSON.stringify(sheet.model), before);
  // An edit that the callback made elsewhere stays, as for any other cell.
  assert.throws(
    () =>
      sheet.fillFormula('A1:A2', 'C1', (row) => {
        sheet.getCell('A4').value = 'edited';
        return results(row);
      }),
    /stop/,
  );
  assert.equal(sheet.getCell('A4').value, 'edited');
  assert.equal(sheet.getCell('A3').formula, 'B3');
  assert.deepEqual(sheet.getCell('A3').value, { sharedFormula: 'A1', result: 3 });
});
