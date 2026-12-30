// Component identity across cells with distinct number formats, as ExcelJS 4.4.0 does.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!referenceOnly) libraries.push(await import('@thegu/excelts'));

const sharedStyle = {
  font: { name: 'Components', size: 12, bold: true, color: { argb: 'FF123456' } },
  border: {
    top: { style: 'thin', color: { argb: 'FF234567' } },
    bottom: { style: 'double', color: { argb: 'FF345678' } },
  },
  fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF456789' } },
  alignment: { horizontal: 'center', vertical: 'middle', wrapText: true },
  protection: { locked: false, hidden: true },
};

async function exercise(Writer, Readers) {
  const book = new Writer.Workbook();
  const sheet = book.addWorksheet('Components');
  for (const [address, value, numFmt] of [
    ['A1', 1234.5, '#,##0.00'],
    ['B1', 1234.5, '$#,##0.00'],
  ]) {
    const cell = sheet.getCell(address);
    cell.value = value;
    // Distinct caller objects ensure import identity comes from matching XLSX records.
    for (const field of Object.keys(sharedStyle)) cell[field] = structuredClone(sharedStyle[field]);
    cell.numFmt = numFmt;
  }

  const bytes = await book.xlsx.writeBuffer();
  for (const Reader of Readers) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    const out = copy.getWorksheet('Components');
    const a = out.getCell('A1');
    const b = out.getCell('B1');
    for (const field of ['font', 'border', 'fill']) assert.equal(a[field], b[field], field);
    for (const field of ['alignment', 'protection']) assert.notEqual(a[field], b[field], field);
    assert.equal(a.numFmt, '#,##0.00');
    assert.equal(b.numFmt, '$#,##0.00');

    a.font.color.argb = 'FFABCDEF';
    a.border.top.color.argb = 'FFBCDEFA';
    a.fill.fgColor.argb = 'FFCDEFAB';
    assert.equal(b.font.color.argb, 'FFABCDEF');
    assert.equal(b.border.top.color.argb, 'FFBCDEFA');
    assert.equal(b.fill.fgColor.argb, 'FFCDEFAB');

    a.font = { name: 'Detached', size: 9, color: { argb: 'FF010203' } };
    a.border = { left: { style: 'dashed', color: { argb: 'FF020304' } } };
    a.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF030405' } };
    a.font.size = 10;
    a.border.left.style = 'medium';
    a.fill.fgColor.argb = 'FF040506';
    assert.equal(b.font.name, 'Components');
    assert.equal(b.font.color.argb, 'FFABCDEF');
    assert.equal(b.border.top.color.argb, 'FFBCDEFA');
    assert.equal(b.fill.fgColor.argb, 'FFCDEFAB');

    const roundtrip = await copy.xlsx.writeBuffer();
    for (const FinalReader of Readers) {
      const verified = await new FinalReader.Workbook().xlsx.load(roundtrip);
      const finalSheet = verified.getWorksheet('Components');
      assert.equal(finalSheet.getCell('A1').font.size, 10);
      assert.equal(finalSheet.getCell('A1').border.left.style, 'medium');
      assert.equal(finalSheet.getCell('A1').fill.fgColor.argb, 'FF040506');
      assert.equal(finalSheet.getCell('B1').font.color.argb, 'FFABCDEF');
      assert.equal(finalSheet.getCell('B1').border.top.color.argb, 'FFBCDEFA');
      assert.equal(finalSheet.getCell('B1').fill.fgColor.argb, 'FFCDEFAB');
      assert.equal(finalSheet.getCell('A1').numFmt, '#,##0.00');
      assert.equal(finalSheet.getCell('B1').numFmt, '$#,##0.00');
    }
  }
}

for (const Writer of libraries) await exercise(Writer, libraries);
console.log(
  `Verified imported shared style components across ${libraries.length ** 3} workbook transfers`,
);
