// Edit the worksheet directly so a needless grid write would lose both edits.
// Compare new and imported tables, before and after commit, across two saves.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const refPath = process.argv.find((arg, i) => i > 1 && arg !== '--reference');
if (!refPath) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(refPath, 'package.json'));
const ExcelJS = requireRef('exceljs');
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');
const libraries = referenceOnly ? [ExcelJS] : [ExcelJS, await import('@thegu/excelts')];
const libraryName = (lib) => (lib === ExcelJS ? 'ExcelJS' : 'ExcelTS');

async function create(Writer, column, imported) {
  const workbook = new Writer.Workbook();
  workbook.addWorksheet('Inventory').addTable({
    name: 'Stock',
    ref: 'A1',
    columns: [{ name: 'Qty', ...column }],
    rows: [[3], [{ formula: '1+1', result: 2 }]],
  });
  return imported ? new Writer.Workbook().xlsx.load(await workbook.xlsx.writeBuffer()) : workbook;
}

function assertCells(sheet, label) {
  assert.equal(sheet.getCell('A2').value, 42, label + ': direct edit');
  assert.deepEqual(
    sheet.getCell('A3').value,
    { formula: 'A2*2', result: 84 },
    label + ': formula cache',
  );
}

export async function compareTableEdits(cases) {
  let transfers = 0;
  let secondReads = 0;
  for (const { name, column, edit, check, checkXml } of cases) {
    async function read(Reader, bytes, label) {
      const book = await new Reader.Workbook().xlsx.load(bytes);
      const sheet = book.getWorksheet('Inventory');
      assertCells(sheet, label);
      check(sheet.getTable('Stock'), Reader === ExcelJS, label);
      return book;
    }
    for (const source of ['fresh', 'imported']) {
      for (const Writer of libraries) {
        const workbook = await create(Writer, column, source === 'imported');
        const sheet = workbook.getWorksheet('Inventory');
        const table = sheet.getTable('Stock');
        sheet.getCell('A2').value = 42;
        sheet.getCell('A3').value = { formula: 'A2*2', result: 84 };
        edit(table);
        for (const stage of ['before commit', 'after commit']) {
          if (stage === 'after commit') table.commit();
          const label = [libraryName(Writer), source, name, stage].join(' ');
          assertCells(sheet, label);
          const bytes = await workbook.xlsx.writeBuffer();
          checkXml?.(bytes, label);
          assertCells(sheet, label);
          for (const Reader of libraries) {
            const transfer = label + ' to ' + libraryName(Reader);
            const book = await read(Reader, bytes, transfer);
            transfers++;
            const second = await book.xlsx.writeBuffer();
            checkXml?.(second, transfer + ' second save');
            for (const SecondReader of libraries) {
              await read(SecondReader, second, transfer + ' to ' + libraryName(SecondReader));
              secondReads++;
            }
          }
        }
      }
    }
  }
  console.log(`Verified ${transfers} table transfers and ${secondReads} second reads`);
}
