// Compare worksheet descriptor ordering during workbook model replacement.
// Usage: node test/compare-model-descriptors.mjs /tmp/excelts-reference [--reference]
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

const cases = [
  ['omitted', undefined, [1, 2, 3], undefined, 1],
  ['empty', [], [1, 2, 3], [-1, -1, -1], 1],
  ['partial duplicate IDs', [2, 2, 1], [3, 2, 1], [-1, 0, 2], 3],
  ['reordered IDs', [3, 1, 2], [3, 1, 2], [0, 1, 2], 3],
];

const names = ['A', 'B', 'C', 'D'];
const values = ['alpha', 'bravo', 'charlie', 'delta'];
function source(Library) {
  const book = new Library.Workbook();
  for (let i = 0; i < 3; i++) book.addWorksheet(names[i]).getCell('A1').value = values[i];
  return structuredClone(book.model);
}

function checkTabs(book, ids, positions, label) {
  assert.deepEqual(
    book.worksheets.map((sheet) => [
      sheet.id,
      sheet.name,
      sheet.orderNo,
      sheet.getCell('A1').value,
    ]),
    ids.map((id, i) => [id, names[id - 1], positions[i], values[id - 1]]),
    label,
  );
  assert.equal(book.getWorksheet().id, 1, label);
  for (const id of ids) assert.equal(book.getWorksheet(names[id - 1]).id, id, label);
}

let transfers = 0;
let pairs = 0;
for (const [sourceName, Source] of libraries) {
  for (const [writerName, Writer] of libraries) {
    for (const [key, descriptors, ids, order, next] of cases) {
      const label = `${sourceName} -> ${writerName} ${key}`;
      const model = source(Source);
      model.worksheets.reverse();
      if (descriptors === undefined) delete model.sheets;
      else model.sheets = descriptors.map((id) => ({ id }));
      const restored = new Writer.Workbook();
      restored.model = model;
      const positions = order ?? Array(3).fill(Writer === ExcelJS ? undefined : 0);
      checkTabs(restored, ids, positions, label);
      restored.addWorksheet('D').getCell('A1').value = values[3];
      checkTabs(restored, [...ids, 4], [...positions, next], label);
      const bytes = await restored.xlsx.writeBuffer();
      for (const [readerName, Reader] of libraries) {
        const loaded = await new Reader.Workbook().xlsx.load(bytes);
        checkTabs(loaded, [...ids, 4], [0, 1, 2, 3], `${label} -> ${readerName}`);
        pairs++;
      }
      transfers++;
    }
  }
}
console.log(`Verified ${transfers} descriptor model replacements and ${pairs} XLSX transfers`);
