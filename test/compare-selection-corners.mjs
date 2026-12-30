// Compare reversed filter, conditional formatting and hyperlink selections.
// Usage: node test/compare-selection-corners.mjs /tmp/excelts-reference [--reference]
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

async function write(Library, streaming) {
  const book = streaming
    ? new Library.stream.xlsx.WorkbookWriter({ useStyles: true })
    : new Library.Workbook();
  const sheet = book.addWorksheet('Data');
  sheet.autoFilter = '$D$6:$B$3';
  sheet.getCell('B3').value = 'Price';
  sheet.addConditionalFormatting({
    ref: 'B6:D3',
    rules: [{ type: 'expression', formulae: ['B3>0'], style: { font: { bold: true } } }],
  });
  sheet.getCell('A1').value = { text: 'Jump', hyperlink: '#Data!D6:B3' };
  const objectFilter = book.addWorksheet('ObjectFilter');
  objectFilter.autoFilter = {
    from: { row: 7, column: 8 },
    to: { row: 9, column: 6 },
  };
  if (!streaming) return book.xlsx.writeBuffer();
  await book.commit();
  return book.stream.read();
}
// ExcelJS reads no link from the location without a relationship that ExcelTS writes.
function check(book, canonical, context, linked) {
  const data = book.getWorksheet('Data');
  assert.equal(data.getCell('B3').value, 'Price');
  assert.equal(data.autoFilter, canonical ? 'B3:D6' : '$D$6:$B$3', `${context} string filter`);
  assert.equal(
    data.conditionalFormattings[0].ref,
    canonical ? 'B3:D6' : 'B6:D3',
    `${context} conditional ref`,
  );
  assert.deepEqual(
    data.conditionalFormattings[0].rules[0].formulae,
    ['B3>0'],
    `${context} formula`,
  );
  assert.equal(data.conditionalFormattings[0].rules[0].style.font.bold, true, context);
  const jump = data.getCell('A1').value;
  if (linked) assert.equal(jump.hyperlink, '#Data!D6:B3', `${context} hyperlink spelling`);
  else assert.equal(jump, 'Jump', `${context} unlinked label`);
  const filter = book.getWorksheet('ObjectFilter').autoFilter;
  assert.equal(filter, canonical ? 'F7:H9' : 'H7:F9', `${context} object filter`);
}

const label = (lib) => (lib === ExcelJS ? 'ExcelJS' : 'ExcelTS');
let reads = 0;
let secondSaves = 0;
for (const Writer of libraries) {
  for (const streaming of [false, true]) {
    const bytes = await write(Writer, streaming);
    for (const Reader of libraries) {
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      const canonical = Writer === ExcelTS || Reader === ExcelTS;
      const path = `${label(Writer)} ${streaming ? 'stream' : 'document'} -> ${label(Reader)}`;
      const linked = !(Writer === ExcelTS && Reader === ExcelJS);
      check(loaded, canonical, path, linked);
      reads++;
      const saved = await loaded.xlsx.writeBuffer();
      for (const Next of libraries) {
        const again = await new Next.Workbook().xlsx.load(saved);
        const kept = linked && !(Reader === ExcelTS && Next === ExcelJS);
        check(again, canonical || Next === ExcelTS, `${path} -> ${label(Next)}`, kept);
        secondSaves++;
      }
    }
  }
}
console.log(`Verified reversed selections: ${reads} reads and ${secondSaves} second saves.`);
