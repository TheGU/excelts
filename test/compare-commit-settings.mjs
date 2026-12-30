#!/usr/bin/env node
// Compare worksheet settings edited around streaming sheet commit with ExcelJS 4.4.0.
// Usage: node test/compare-commit-settings.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

const validation = (formulae) => ({ type: 'whole', operator: 'greaterThan', formulae });
function expectSettings(sheet, label, filter, formula, protectedAtCommit) {
  assert.equal(sheet.autoFilter, filter, `${label} autoFilter`);
  assert.deepEqual(
    sheet.dataValidations.model,
    { B2: validation([formula]) },
    `${label} validation`,
  );
  assert.equal(Boolean(sheet.sheetProtection), protectedAtCommit, `${label} protection`);
}

async function create(Lib, streaming) {
  const book = streaming ? new Lib.stream.xlsx.WorkbookWriter() : new Lib.Workbook();
  const first = book.addWorksheet('First');
  const second = book.addWorksheet('Second');
  first.autoFilter = { from: 'A1', to: 'B3' };
  first.dataValidations.add('B2', validation([3]));
  first.getRow(2).addPageBreak(1, 3);
  second.autoFilter = 'A1:C3';
  second.dataValidations.add('B2', validation([4]));
  second.getRow(2).addPageBreak(1, 3);
  await first.protect('');
  if (streaming) first.commit();
  first.autoFilter.to = 'E3';
  first.dataValidations.add('B2', validation([5]));
  first.rowBreaks[0].max = 5;
  first.unprotect();
  second.autoFilter = { from: 'A1', to: 'F3' };
  second.dataValidations.add('B2', validation([6]));
  second.rowBreaks[0].max = 5;
  await second.protect('');
  second.unprotect();
  if (!streaming) return book.xlsx.writeBuffer();
  second.commit();
  await book.commit();
  return book.stream.read();
}

let transfers = 0;
let secondSaves = 0;
for (const Writer of libraries) {
  for (const streaming of [false, true]) {
    const bytes = await create(Writer, streaming);
    const parts = unzipSync(bytes);
    for (const i of [1, 2]) {
      const xml = strFromU8(parts[`xl/worksheets/sheet${i}.xml`]);
      const max = streaming && i === 1 ? 2 : 5;
      assert.match(xml, new RegExp(`<rowBreaks[^>]*><brk[^>]*id="2"[^>]*max="${max}"`));
    }
    for (const Reader of libraries) {
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      const sheet = loaded.getWorksheet('First');
      const other = loaded.getWorksheet('Second');
      expectSettings(sheet, 'First', streaming ? 'A1:B3' : 'A1:E3', streaming ? 3 : 5, streaming);
      expectSettings(other, 'Second', 'A1:F3', 6, false);
      // ExcelJS writes the breaks but drops them on document import.
      assert.deepEqual(
        sheet.rowBreaks.map((b) => b.max),
        Reader === ExcelJS ? [] : [streaming ? 2 : 5],
      );
      assert.deepEqual(
        other.rowBreaks.map((b) => b.max),
        Reader === ExcelJS ? [] : [5],
      );
      sheet.autoFilter = 'A1:G4';
      sheet.dataValidations.add('C3', validation([7]));
      const second = await loaded.xlsx.writeBuffer();
      for (const Next of libraries) {
        const copy = await new Next.Workbook().xlsx.load(second);
        const saved = copy.getWorksheet('First');
        assert.equal(saved.autoFilter, 'A1:G4', 'second save autoFilter');
        assert.equal(Boolean(saved.sheetProtection), streaming);
        assert.deepEqual(
          saved.rowBreaks.map((b) => b.max),
          Reader === ExcelJS || Next === ExcelJS ? [] : [streaming ? 2 : 5],
        );
        assert.deepEqual(
          saved.dataValidations.model,
          {
            B2: validation(streaming ? [3] : [5]),
            C3: validation([7]),
          },
          'second save validations',
        );
        secondSaves++;
      }
      transfers++;
    }
  }
}
console.log(`Verified ${transfers} settings transfers and ${secondSaves} second saves`);
