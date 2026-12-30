// Compare worksheet creation options and per-sheet shared-string settings.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';

const prefix = process.argv.slice(2).find((arg) => arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!process.argv.includes('--reference')) libraries.push(await import('@thegu/excelts'));

const colors = [
  { argb: 'FF123456' },
  { argb: 'FF234567' },
  { theme: 3, tint: 0.25 },
  { indexed: 7 },
];

function addSheets(book, streaming) {
  // Suppress only ExcelJS's synchronous deprecation traces.
  const trace = console.trace;
  console.trace = () => {};
  try {
    for (const [i, color] of colors.entries()) {
      const options = streaming ? { tabColor: color } : i === 0 ? color.argb : color;
      book.addWorksheet('Color' + i, options).getCell('A1').value = 'color';
    }
    book
      .addWorksheet('Nested', {
        properties: { tabColor: { argb: 'FF0000FF' } },
        tabColor: { argb: 'FFFF0000' },
      })
      .getCell('A1').value = 'nested';
  } finally {
    console.trace = trace;
  }
  book.addWorksheet('Filter string', { autoFilter: 'A1:B2' }).getCell('A1').value = 'filter';
  book
    .addWorksheet('Filter object', { autoFilter: { from: 'B2', to: { row: 5, column: 6 } } })
    .getCell('B2').value = 'filter';
}

async function verifyOptions(Writer, streaming) {
  const book = streaming ? new Writer.stream.xlsx.WorkbookWriter() : new Writer.Workbook();
  addSheets(book, streaming);
  if (streaming) await book.commit();
  const bytes = streaming ? book.stream.read() : await book.xlsx.writeBuffer();
  for (const Reader of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    for (const [i, color] of colors.entries())
      assert.deepEqual(copy.getWorksheet('Color' + i).properties.tabColor, color);
    assert.deepEqual(copy.getWorksheet('Nested').properties.tabColor, { argb: 'FF0000FF' });
    assert.equal(copy.getWorksheet('Filter string').autoFilter, 'A1:B2');
    assert.equal(copy.getWorksheet('Filter object').autoFilter, 'B2:F5');
  }
}

async function verifyStrings(Writer, defaultValue) {
  const book = new Writer.stream.xlsx.WorkbookWriter({ useSharedStrings: defaultValue });
  const flags = [!defaultValue, defaultValue, true, false];
  for (const [i, shared] of flags.entries()) {
    const sheet = book.addWorksheet('S' + i, i === 1 ? {} : { useSharedStrings: shared });
    const status = () => [sheet.startedData, sheet.hasComments, sheet.committed];
    const row = sheet.addRow(['repeat', 'row' + i]);
    if (i === 1) row.getCell(1).note = 'Review';
    assert.deepEqual(status(), [false, false, false]);
    row.commit();
    assert.deepEqual(status(), [true, i === 1, false]);
    sheet.commit();
    assert.deepEqual(status(), [true, i === 1, true]);
  }
  const empty = book.addWorksheet('Empty');
  await book.commit();
  assert.deepEqual([empty.startedData, empty.hasComments, empty.committed], [false, false, true]);
  const data = book.stream.read();
  const files = unzipSync(data);
  const strings = strFromU8(files['xl/sharedStrings.xml']);
  for (const [i, shared] of flags.entries()) {
    const body = strFromU8(files[`xl/worksheets/sheet${i + 1}.xml`]);
    assert.equal(body.includes('t="s"'), shared, `default ${defaultValue}, S${i} shared`);
    assert.equal(body.includes(Writer === ExcelJS ? 't="str"' : 't="inlineStr"'), !shared);
    assert.equal(strings.includes('row' + i), shared);
  }
  for (const Reader of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(data);
    for (const i of flags.keys()) {
      const sheet = copy.getWorksheet('S' + i);
      assert.equal(sheet.getCell('A1').value, 'repeat');
      assert.equal(sheet.getCell('B1').value, 'row' + i);
    }
  }
}
for (const Writer of libraries) {
  for (const value of [false, true]) {
    await verifyOptions(Writer, value);
    await verifyStrings(Writer, value);
  }
}
console.log(
  `Verified worksheet colors, filters and shared-string overrides in ${4 * libraries.length ** 2} transfers`,
);
