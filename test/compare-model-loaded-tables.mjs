#!/usr/bin/env node
// Compare tables restored from ExcelJS-loaded XLSX workbook models.
// Usage: node test/compare-model-loaded-tables.mjs /tmp/excelts-reference [--reference]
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
const libraries = ExcelTS
  ? [
      ['ExcelJS', ExcelJS],
      ['ExcelTS', ExcelTS],
    ]
  : [['ExcelJS', ExcelJS]];

const fixtures = [
  { name: 'Simple', ref: 'A1', row: 1, col: 1, end: 'B', headers: true, totals: false },
  { name: 'Totals', ref: 'B2', row: 2, col: 2, end: 'C', headers: true, totals: true },
  { name: 'Offset', ref: 'C3', row: 3, col: 3, end: 'D', headers: false, totals: false },
];

function setup(Library, fixture) {
  const book = new Library.Workbook();
  const sheet = book.addWorksheet(fixture.name);
  sheet
    .addTable({
      name: `${fixture.name}Table`,
      ref: fixture.ref,
      headerRow: fixture.headers,
      totalsRow: fixture.totals,
      style: { theme: 'TableStyleMedium2', showRowStripes: true },
      columns: [
        { name: 'Item' },
        {
          name: 'Qty',
          ...(fixture.totals && {
            totalsRowFunction: 'sum',
            totalsRowResult: 8,
            style: { font: { bold: true }, numFmt: '0.00' },
          }),
        },
      ],
      rows: [
        ['Pen', 5],
        ['Box', 3],
      ],
    })
    .commit();
  if (fixture.name === 'Simple')
    sheet.addConditionalFormatting({
      ref: 'B2:B3',
      rules: [{ type: 'expression', formulae: ['B2>0'], style: { font: { bold: true } } }],
    });
  return book;
}

function check(book, fixture, appended, label) {
  const sheet = book.getWorksheet(fixture.name);
  const table = sheet.getTable(`${fixture.name}Table`);
  assert.ok(table, `${label}: table exists`);
  assert.equal(table.model.style.theme, 'TableStyleMedium2', `${label}: theme`);
  assert.equal(table.model.headerRow, fixture.headers, `${label}: header setting`);
  assert.equal(table.model.totalsRow, fixture.totals, `${label}: totals setting`);
  const expected = [
    ...(fixture.headers ? [['Item', 'Qty']] : []),
    ['Pen', 5],
    ['Box', 3],
    ...(appended ? [['Cup', 7]] : []),
    ...(fixture.totals
      ? [['Total', { formula: `SUBTOTAL(109,${fixture.name}Table[Qty])`, result: 8 }]]
      : []),
  ];
  const range = fixture.ref + ':' + fixture.end + (fixture.row + expected.length - 1);
  assert.equal(table.model.tableRef, range, label + ' table range');
  const actual = expected.map((_, r) =>
    [0, 1].map((c) => sheet.getCell(fixture.row + r, fixture.col + c).value),
  );
  assert.deepEqual(actual, expected, label + ' grid');
  if (fixture.name === 'Simple') {
    const [group] = sheet.conditionalFormattings;
    assert.equal(group.ref, 'B2:B3', label);
    assert.equal(group.rules[0].style.font.bold, true, label);
  }
  if (fixture.totals) {
    const cell = sheet.getCell(fixture.row + 1, fixture.col + 1);
    assert.equal(cell.font.bold, true, label + ' data font');
    assert.equal(cell.numFmt, '0.00', label + ' data number format');
    if (appended)
      assert.equal(
        sheet.getCell(fixture.row + 3, fixture.col + 1).numFmt,
        '0.00',
        label + ' appended format',
      );
  }
}

let imports = 0,
  pairs = 0,
  saves = 0;
for (const fixture of fixtures) {
  const source = setup(ExcelJS, fixture);
  const bytes = await source.xlsx.writeBuffer();
  const loaded = await new ExcelJS.Workbook().xlsx.load(bytes);
  const loadedTable = loaded.getWorksheet(fixture.name).getTable(`${fixture.name}Table`);
  assert.equal(loadedTable.model.ref, undefined, `${fixture.name}: loaded model has no ref`);
  assert.equal(loadedTable.model.rows, undefined, `${fixture.name}: loaded model has no rows`);
  check(loaded, fixture, false, fixture.name + ' ExcelJS readback');

  for (const [targetName, Target] of libraries) {
    const restored = new Target.Workbook();
    restored.model = structuredClone(loaded.model);
    check(restored, fixture, false, `${fixture.name} ExcelJS model -> ${targetName}`);
    const appended = Target === ExcelTS;
    if (appended) {
      const table = restored.getWorksheet(fixture.name).getTable(`${fixture.name}Table`);
      assert.deepEqual(table.rows, [
        ['Pen', 5],
        ['Box', 3],
      ]);
      if (fixture.totals) {
        assert.equal(table.getColumn(1).style.numFmt, '0.00');
        assert.equal(table.getColumn(1).totalsRowResult, 8);
      }
      table.addRow(['Cup', 7]);
      table.commit();
      check(restored, fixture, true, `${fixture.name} appended -> ${targetName}`);
    }
    check(loaded, fixture, false, `${fixture.name} source unchanged`);
    imports++;
    const output = await restored.xlsx.writeBuffer();
    for (const [readerName, Reader] of libraries) {
      const reread = await new Reader.Workbook().xlsx.load(output);
      check(reread, fixture, appended, `${fixture.name} -> ${readerName}`);
      const secondBytes = await reread.xlsx.writeBuffer();
      for (const [secondName, Second] of libraries) {
        const second = await new Second.Workbook().xlsx.load(secondBytes);
        check(second, fixture, appended, `${fixture.name} second save -> ${secondName}`);
        saves++;
      }
      pairs++;
    }
  }
}
console.log(
  `Verified ${imports} ExcelJS loaded table model imports, ${pairs} reader/writer pairs and ${saves} second saves.`,
);
