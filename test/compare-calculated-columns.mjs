// Compare calculated table column metadata and cached grid formulas.
// Usage: node test/compare-calculated-columns.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

const body = 'Costs[[#This Row],[Units]]*5';
const total = 'SUM(Costs[Amount])';
const tablePath = 'xl/tables/table1.xml';
const elements = `<calculatedColumnFormula>${body}</calculatedColumnFormula><totalsRowFormula>${total}</totalsRowFormula>`;

async function initial() {
  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet('Data');
  sheet.addTable({
    name: 'Costs',
    ref: 'A1',
    totalsRow: true,
    columns: [
      { name: 'Units' },
      { name: 'Amount', totalsRowFunction: 'custom', totalsRowFormula: total, totalsRowResult: 10 },
    ],
    rows: [[2, { formula: body, result: 10 }]],
  });
  // ExcelJS writes the cell formulas but omits both table formula elements.
  const parts = unzipSync(await book.xlsx.writeBuffer());
  const xml = strFromU8(parts[tablePath]).replace(
    /(<tableColumn [^>]*name="Amount"[^>]*)\/>/,
    '$1>' + elements + '</tableColumn>',
  );
  assert.ok(xml.includes(elements));
  parts[tablePath] = strToU8(xml);
  return zipSync(parts);
}

function inspect(book) {
  const sheet = book.getWorksheet('Data');
  assert.equal(sheet.getCell('B2').formula, body);
  assert.equal(sheet.getCell('B2').result, 10);
  assert.equal(sheet.getCell('B3').formula, total);
  assert.equal(sheet.getCell('B3').result, 10);
}

const source = await initial();
let saves = 0;
for (const Reader of libraries) {
  const copy = await new Reader.Workbook().xlsx.load(source);
  inspect(copy);
  const savedBytes = await copy.xlsx.writeBuffer();
  const xml = strFromU8(unzipSync(savedBytes)[tablePath]);
  if (Reader === ExcelTS) assert.ok(xml.includes(elements));
  else assert.doesNotMatch(xml, /<calculatedColumnFormula/);
  for (const Next of libraries) {
    const second = await new Next.Workbook().xlsx.load(savedBytes);
    inspect(second);
    saves++;
  }
}
console.log(
  `Verified calculated column metadata and caches in ${libraries.length} reads and ${saves} second reads`,
);
