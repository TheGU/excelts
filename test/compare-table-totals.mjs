// Compare all documented table totals, keeping worksheet formulas distinct
// from the reader's reconstruction of table column metadata.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import ExcelTS from '@thegu/excelts';
import { totalsTable } from './table-examples.mjs';

const prefix = process.argv[2];
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const requireRef = createRequire(resolve(prefix, 'package.json'));
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');
const ExcelJS = requireRef('exceljs');
const libraries = [ExcelJS, ExcelTS];

function check(sheet, writer, reader, { fresh = false, renamed = false } = {}) {
  const table = sheet.getTable('Stats');
  const original = totalsTable();
  assert.equal(sheet.getCell('A5').value, 'Total');
  assert.equal(sheet.getCell('B5').value, null);
  assert.equal(table.getColumn(0).totalsRowLabel, 'Total');
  const [stdDev, variance] = writer === ExcelJS ? [106, 107] : [107, 110];
  const codes = [null, null, 101, 102, 103, 104, 105, stdDev, variance, 109];
  for (const [i, field] of original.columns.entries()) {
    const column = table.getColumn(i);
    const cell = sheet.getCell(5, i + 1);
    const name = renamed && i === 7 ? 'Spread' : field.name;
    const formula =
      field.totalsRowFormula ?? (codes[i] ? `SUBTOTAL(${codes[i]},Stats[${name}])` : undefined);
    assert.equal(column.name, name);
    assert.equal(column.totalsRowFunction, field.totalsRowFunction);
    assert.equal(cell.formula, formula, name);
    assert.equal(cell.result, field.totalsRowResult, name);
    if (fresh) assert.equal(table.getFormula(column), formula ?? null, name);
    if (!fresh)
      assert.equal(
        column.totalsRowResult,
        reader === ExcelJS ? undefined : field.totalsRowResult,
        name,
      );
  }
}

let transfers = 0;
for (const Writer of libraries) {
  const source = new Writer.Workbook();
  const sheet = source.addWorksheet('Report');
  const table = sheet.addTable(totalsTable());
  for (const renamed of [false, true]) {
    if (renamed) {
      table.getColumn(7).name = 'Spread';
      table.commit();
    }
    check(sheet, Writer, Writer, { fresh: true, renamed });
    const bytes = await source.xlsx.writeBuffer();
    for (const Reader of libraries) {
      const copy = await new Reader.Workbook().xlsx.load(bytes);
      const restored = copy.getWorksheet('Report');
      check(restored, Writer, Reader, { renamed });
      restored.getTable('Stats').commit();
      check(restored, Writer, Reader, { renamed });
      transfers++;
      if (Reader === ExcelTS && !renamed) {
        // A changed table draft regenerates built-in formulas with Excel codes.
        const imported = restored.getTable('Stats');
        imported.getColumn(7).name = 'Spread';
        imported.commit();
        const edited = await copy.xlsx.writeBuffer();
        for (const Next of libraries) {
          const saved = await new Next.Workbook().xlsx.load(edited);
          check(saved.getWorksheet('Report'), ExcelTS, Next, { renamed: true });
          transfers++;
        }
      }
    }
  }
}
console.log(
  'Verified ten table totals functions, commits and renames in ' + transfers + ' XLSX transfers',
);
