// Compare public shared cell styles and style transfers with ExcelJS 4.4.0.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { Readable } from 'node:stream';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!referenceOnly) libraries.push(await import('@thegu/excelts'));
const copy = (value) => JSON.parse(JSON.stringify(value));

async function exercise(Writer, Readers) {
  const book = new Writer.Workbook();
  const sheet = book.addWorksheet('Shared');
  const shared = {
    font: { name: 'Caller', size: 12 },
    fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFF0000' } },
    numFmt: '0.00',
  };
  const a = sheet.getCell('A1');
  const b = sheet.getCell('B1');
  a.value = 12.5;
  b.value = 12.5;
  a.style = shared;
  b.style = shared;
  assert.equal(a.style, shared);
  assert.equal(b.style, shared);
  shared.font.size = 18;
  shared.numFmt = '0.000';
  assert.equal(a.style.font.size, 18);
  assert.equal(b.style.numFmt, '0.000');
  const replacement = { font: { name: 'Replacement', size: 9 }, numFmt: '0%' };
  a.style = replacement;
  replacement.font.size = 10;
  assert.equal(a.style, replacement);
  assert.equal(a.style.font.size, 10);
  assert.equal(b.style.font.size, 18);

  // Assigning the whole style sets defaults for subsequent cells.
  const rowStyle = { font: { italic: true, size: 11 }, numFmt: '0.0' };
  const colStyle = { font: { bold: true, size: 13 }, numFmt: '$0.00' };
  sheet.getCell('C2').value = 2.5;
  sheet.getCell('D3').value = 4.5;
  const rowFont = rowStyle.font;
  const colFont = colStyle.font;
  sheet.getRow(2).style = rowStyle;
  sheet.getColumn(4).style = colStyle;
  assert.equal(sheet.getRow(2).style, rowStyle);
  assert.equal(sheet.getColumn(4).style, colStyle);
  assert.equal(sheet.getCell('G2').font, rowFont);
  assert.equal(sheet.getCell('D4').font, colFont);
  assert.equal(sheet.getCell('C2').style.font, undefined);
  assert.equal(sheet.getCell('D3').style.font, undefined);
  sheet.getRow(2).font = rowFont;
  sheet.getColumn(4).font = colFont;
  rowFont.size = 15;
  colFont.size = 14;
  assert.equal(sheet.getCell('C2').style.font.size, 15);
  assert.equal(sheet.getCell('G2').style.font.size, 15);
  assert.equal(sheet.getCell('D3').style.font.size, 14);
  assert.equal(sheet.getCell('D4').style.font.bold, true);

  const aliasStyle = { font: { name: 'Alias', size: 17 }, numFmt: '0.000' };
  sheet.getCell('G1').value = 1.25;
  sheet.getCell('H1').value = 1.25;
  sheet.getCell('G1').style = structuredClone(aliasStyle);
  sheet.getCell('H1').style = structuredClone(aliasStyle);

  sheet.mergeCells('E1:F1');
  const master = sheet.getCell('E1');
  const merged = sheet.getCell('F1');
  const mergedStyle = { font: { name: 'Merged', size: 10 }, numFmt: '0.00' };
  master.value = 7.25;
  master.style = mergedStyle;
  mergedStyle.font.size = 16;
  assert.equal(master.style.font.size, 16);
  assert.notEqual(master.style, merged.style);
  assert.equal(merged.font, undefined);
  assert.equal(merged.value, master.value);

  const bytes = await book.xlsx.writeBuffer();
  for (const Reader of Readers) {
    const imported = await new Reader.Workbook().xlsx.load(bytes);
    const out = imported.getWorksheet('Shared');
    assert.equal(out.getCell('A1').style.font.size, 10);
    assert.equal(out.getCell('A1').style.numFmt, '0%');
    assert.equal(out.getCell('B1').style.font.size, 18);
    assert.equal(out.getCell('B1').style.numFmt, '0.000');
    assert.equal(out.getCell('C2').style.font.size, 15);
    assert.equal(out.getCell('D3').style.font.size, 14);
    assert.equal(out.getCell('E1').style.font.size, 16);
    assert.deepEqual(copy(out.getCell('F1').style), {});
    // Equal style records in one imported document share the indexed model.
    assert.equal(out.getCell('G1').style, out.getCell('H1').style);
    out.getCell('G1').style.font.size = 22;
    assert.equal(out.getCell('H1').style.font.size, 22);
    const independent = await new Reader.Workbook().xlsx.load(bytes);
    assert.notEqual(
      independent.getWorksheet('Shared').getCell('G1').style,
      out.getCell('G1').style,
    );
  }
}

async function streaming(Writer, Readers) {
  const book = new Writer.stream.xlsx.WorkbookWriter({ useStyles: true });
  const sheet = book.addWorksheet('Capture');
  const style = { font: { name: 'Captured', size: 12 }, numFmt: '0.00' };
  const row = sheet.addRow([3.5]);
  row.getCell(1).style = style;
  style.font.size = 20;
  row.commit();
  style.font.size = 30;
  await book.commit();
  const bytes = book.stream.read();
  for (const Reader of Readers) {
    const doc = await new Reader.Workbook().xlsx.load(bytes);
    assert.equal(doc.getWorksheet('Capture').getCell('A1').style.font.size, 20);
    assert.equal(doc.getWorksheet('Capture').getCell('A1').style.numFmt, '0.00');
    const reader = new Reader.stream.xlsx.WorkbookReader(Readable.from([bytes]), {
      styles: 'cache',
      sharedStrings: 'cache',
    });
    const rows = [];
    for await (const ws of reader)
      for await (const captured of ws) rows.push(copy(captured.getCell(1).style));
    assert.equal(rows.length, 1);
    assert.equal(rows[0].font.size, 20);
    assert.equal(rows[0].numFmt, '0.00');
  }
}

for (const Writer of libraries) {
  await exercise(Writer, libraries);
  await streaming(Writer, libraries);
}
console.log(
  `Verified shared cell styles and ${libraries.length ** 2 * 2} document/stream transfers`,
);
