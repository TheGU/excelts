import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook, FormulaType, ValueType } from 'excelts';
import { strFromU8, unzipSync, zipSync, strToU8 } from 'fflate';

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
  s.fillFormula('A1:B2', '1');
  const files = unzipSync(await w.xlsx.writeBuffer());
  const path = 'xl/worksheets/sheet1.xml';
  files[path] = strToU8(strFromU8(files[path]).replace(/si="0"\/>/, 'si="999"/>'));
  await assert.rejects(w.xlsx.load(zipSync(files)));
  assert.equal(w.getWorksheet(), s);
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
