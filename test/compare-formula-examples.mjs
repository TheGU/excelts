import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import * as ExcelTS from '@thegu/excelts';
import { addFormulaExamples } from './formula-examples.mjs';
if (!process.argv[2]) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(process.argv[2], 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libs = [ExcelJS, ExcelTS];
function check(book, lib, filled, unresolved = false) {
  const { ValueType, FormulaType } = lib;
  const cell = (name, address) => book.getWorksheet(name).getCell(address);
  for (const [name, text] of [
    ['Sum', 'A1+A2'],
    ['Function', 'SUM(A1,A2)'],
  ]) {
    const c = cell(name, 'A3');
    assert.equal(c.type, ValueType.Formula);
    assert.equal(c.effectiveType, ValueType.Number);
    assert.equal(c.formula, text);
    assert.equal(c.result, 7);
  }
  assert.deepEqual(cell('Manual', 'A2').value, {
    formula: 'A1',
    result: 10,
    shareType: 'shared',
    ref: 'A2:B3',
  });
  assert.equal(cell('Manual', 'B2').formula, unresolved ? undefined : 'B1');
  assert.equal(cell('Manual', 'B2').result, 10);
  assert.deepEqual([FormulaType.None, FormulaType.Master, FormulaType.Shared], [0, 1, 2]);
  assert.equal(cell('Types', 'A1').formulaType, undefined);
  assert.equal(cell('Types', 'A3').formulaType, FormulaType.Master);
  assert.equal(cell('Types', 'B3').formulaType, FormulaType.Shared);
  assert.deepEqual(cell('Array', 'A2').value, {
    formula: 'A1',
    result: 10,
    shareType: 'array',
    ref: 'A2:B3',
  });
  assert.equal(cell('Array', 'B3').value, null);
  if (!filled) return;
  for (const [name, last] of [
    ['Flat', 10],
    ['Callback', 100],
  ]) {
    for (let n = 2; n <= last; n++) {
      const c = cell(name, 'A' + n);
      assert.equal(c.formula, 'A' + (n - 1) + '+1');
      assert.equal(c.result, n);
      assert.equal(c.formulaType, n === 2 ? FormulaType.Master : FormulaType.Shared);
    }
  }
  assert.deepEqual(cell('Filled', 'A2').value, {
    formula: 'A1',
    result: 1,
    shareType: 'array',
    ref: 'A2:B3',
  });
  for (const address of ['A3', 'B2', 'B3']) {
    assert.equal(cell('Filled', address).value, 1);
    assert.equal(cell('Filled', address).formula, undefined);
  }
}
for (const lib of libs)
  for (const streaming of [false, true]) {
    const book = streaming ? new lib.stream.xlsx.WorkbookWriter() : new lib.Workbook();
    const filled = addFormulaExamples(book);
    const upstreamStream = lib === ExcelJS && streaming;
    assert.equal(filled, !upstreamStream);
    check(book, lib, filled, upstreamStream);
    if (streaming) {
      if (filled) {
        const sheet = book.getWorksheet('Callback');
        sheet.getRow(2).commit();
        assert.equal(sheet.getCell('A100').formula, 'A99+1');
      }
      await book.commit();
    }
    const bytes = streaming ? book.stream.read() : await book.xlsx.writeBuffer();
    for (const reader of libs) check(await new reader.Workbook().xlsx.load(bytes), reader, filled);
  }
console.log(
  'Verified ten formula examples across eight transfers including the ExcelJS streaming subset',
);
