#!/usr/bin/env node
// Compare sparse table row commits across ExcelJS 4.4.0 and ExcelTS.
// Usage: node test/compare-sparse-table-rows.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];
const rowInputs = [
  ['left', , 'right'],
  ['left', undefined, 'right'],
  ['left', null, 'right'],
];
const libName = (Library) => (Library === ExcelJS ? 'ExcelJS' : 'ExcelTS');

function create(Library, appendSparseRow = false) {
  const workbook = new Library.Workbook();
  const sheet = workbook.addWorksheet('Sparse');
  for (let row = 2; row <= 4; row++) {
    const cell = sheet.getCell(row, 2);
    cell.value = 42;
    cell.font = { italic: true };
  }
  const table = sheet.addTable({
    name: 'Items',
    ref: 'A1',
    columns: [
      { name: 'First' },
      { name: 'Middle', style: { font: { bold: true } } },
      { name: 'Last' },
    ],
    rows: structuredClone(rowInputs),
  });
  if (appendSparseRow) {
    const cell = sheet.getCell('B5');
    cell.value = 42;
    cell.font = { italic: true };
    table.addRow(['added', , 'last']);
    table.commit();
  }
  return { workbook, sheet };
}

function check(sheet, appended, label, checkShape = false) {
  const inputs = appended ? [...rowInputs, ['added', , 'last']] : rowInputs;
  for (const [i, input] of inputs.entries()) {
    const row = i + 2;
    const cell = sheet.getCell(row, 2);
    const present = Object.hasOwn(input, 1);
    assert.equal(sheet.getCell(row, 1).value, input[0], `${label} A${row}`);
    assert.equal(sheet.getCell(row, 3).value, input[2], `${label} C${row}`);
    assert.equal(cell.value, present ? null : 42, `${label} B${row} value`);
    assert.equal(Boolean(cell.font.italic), !present, `${label} B${row} original font`);
    assert.equal(Boolean(cell.font.bold), present, `${label} B${row} column style`);
    if (checkShape) {
      const values = sheet.getTable('Items').model.rows[i];
      assert.equal(values.length, 3);
      assert.equal(Object.hasOwn(values, 1), present, `${label} B${row} slot`);
    }
  }
}

let modelTransfers = 0;
let reads = 0;
let secondSaves = 0;
for (const Library of libraries) {
  for (const appendSparseRow of [false, true]) {
    const original = create(Library, appendSparseRow);
    const originalModel = structuredClone(original.workbook.model);
    check(original.sheet, appendSparseRow, `${libName(Library)} fresh`, true);
    const bytes = await original.workbook.xlsx.writeBuffer();
    const reloadedWorkbook = await new Library.Workbook().xlsx.load(bytes);
    if (ExcelTS)
      for (const [stage, model] of [
        ['fresh', originalModel],
        ['written', structuredClone(original.workbook.model)],
        ['reloaded', structuredClone(reloadedWorkbook.model)],
      ]) {
        for (const mode of ['worksheet', 'workbook']) {
          const target = new ExcelTS.Workbook();
          if (mode === 'workbook') target.model = structuredClone(model);
          else target.addWorksheet('Sparse').model = structuredClone(model.worksheets[0]);
          check(
            target.getWorksheet('Sparse'),
            appendSparseRow,
            `${libName(Library)} ${stage} ${mode}`,
            stage !== 'reloaded',
          );
          modelTransfers++;
        }
      }
    for (const Reader of libraries) {
      const label = `${libName(Library)} -> ${libName(Reader)}${appendSparseRow ? ' addRow' : ''}`;
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      check(loaded.getWorksheet('Sparse'), appendSparseRow, label);
      reads++;
      const saved = await loaded.xlsx.writeBuffer();
      for (const Final of libraries) {
        const finalBook = await new Final.Workbook().xlsx.load(saved);
        check(finalBook.getWorksheet('Sparse'), appendSparseRow, `${label} -> ${libName(Final)}`);
        secondSaves++;
      }
    }
  }
}
console.log(
  `Verified sparse table rows: ${modelTransfers} model transfers, ${reads} document reads, ${secondSaves} second saves.`,
);
