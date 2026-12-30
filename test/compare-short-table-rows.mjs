#!/usr/bin/env node
// Compare short table rows and short addColumn values across ExcelJS and ExcelTS.
// Usage: node test/compare-short-table-rows.mjs /tmp/excelts-reference [--reference]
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
const name = (Library) => (Library === ExcelJS ? 'ExcelJS' : 'ExcelTS');

const scenarios = [
  {
    id: 'fresh and appended rows',
    rows: [[], ['one']],
    edit(table) {
      table.addRow(['two']);
    },
    draft: [[], ['one'], ['two']],
    grid: [
      [null, null, 'tail'],
      ['one', null, 'tail'],
      ['two', null, 'tail'],
    ],
    keepStyle: true,
  },
  {
    id: 'missing column values',
    rows: [
      ['one', 10, 'A'],
      ['two', 20, 'B'],
      ['three', 30, 'C'],
    ],
    edit(table) {
      table.addColumn({ name: 'New' }, ['first']);
    },
    draft: [
      ['one', 10, 'A', 'first'],
      ['two', 20, 'B', null],
      ['three', 30, 'C', null],
    ],
  },
  {
    id: 'insert past the end of each row',
    rows: [['one'], ['two', 20], []],
    edit(table) {
      table.addColumn({ name: 'New' }, ['first', 'second', 'third'], 2);
    },
    draft: [['one', 'first'], ['two', 20, 'second'], ['third']],
    grid: [
      ['one', 'first', null, null],
      ['two', 20, 'second', null],
      ['third', null, null, null],
    ],
  },
];

function create(Library, scenario) {
  const workbook = new Library.Workbook();
  const sheet = workbook.addWorksheet('Rows');
  if (scenario.keepStyle) {
    for (const address of ['C2', 'C3', 'C4']) {
      sheet.getCell(address).value = 'tail';
      sheet.getCell(address).font = { italic: true };
    }
  } else if (!scenario.grid) sheet.getCell('D4').value = 'clear me';
  const table = sheet.addTable({
    name: 'Items',
    ref: 'A1',
    columns: [{ name: 'A' }, { name: 'B' }, { name: 'C', style: { font: { bold: true } } }],
    rows: structuredClone(scenario.rows),
  });
  scenario.edit(table);
  table.commit();
  return workbook;
}

function check(book, scenario, label, draft = false) {
  const sheet = book.getWorksheet('Rows');
  const table = sheet.getTable('Items');
  const grid = scenario.grid ?? scenario.draft;
  assert.equal(table.model.tableRef, grid[0].length === 3 ? 'A1:C4' : 'A1:D4', label);
  if (draft) {
    const rows = table.model.rows.map((row) => row.map((value) => value ?? null));
    assert.deepEqual(rows, scenario.draft, label);
  }
  for (const [index, row] of grid.entries()) {
    const actual = row.map((_, i) => sheet.getCell(index + 2, i + 1).value);
    assert.deepEqual(actual, row, label);
    if (scenario.keepStyle) {
      const font = sheet.getCell(index + 2, 3).font;
      assert.equal(font.italic, true, label);
      assert.ok(!font.bold, label);
    }
  }
}

let modelTransfers = 0;
let reads = 0;
let secondSaves = 0;
for (const scenario of scenarios)
  for (const Library of libraries) {
    const original = create(Library, scenario);
    const label = `${scenario.id} ${name(Library)}`;
    check(original, scenario, label, true);
    const fresh = structuredClone(original.model);
    const bytes = await original.xlsx.writeBuffer();
    if (ExcelTS) {
      const reloaded = await new Library.Workbook().xlsx.load(bytes);
      for (const [stage, model] of [
        ['fresh', fresh],
        ['written', original.model],
        ['reloaded', reloaded.model],
      ])
        for (const mode of ['worksheet', 'workbook']) {
          const target = new ExcelTS.Workbook();
          if (mode === 'workbook') target.model = structuredClone(model);
          else target.addWorksheet('Rows').model = structuredClone(model.worksheets[0]);
          check(target, scenario, `${label} ${stage} ${mode}`, stage !== 'reloaded');
          modelTransfers++;
        }
    }
    for (const Reader of libraries) {
      const path = `${label} -> ${name(Reader)}`;
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      check(loaded, scenario, path);
      reads++;
      const saved = await loaded.xlsx.writeBuffer();
      for (const Final of libraries) {
        const result = await new Final.Workbook().xlsx.load(saved);
        check(result, scenario, `${path} -> ${name(Final)}`);
        secondSaves++;
      }
    }
  }
console.log(
  `Verified short table rows: ${modelTransfers} model transfers, ${reads} document reads, ${secondSaves} second saves.`,
);
