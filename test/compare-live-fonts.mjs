// Live font identity, mutation and committed-row behavior against ExcelJS 4.4.0.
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

function snapshot(cell) {
  const font = { ...cell.font };
  if (cell.font.color) font.color = { ...cell.font.color };
  return font;
}

async function exercise(Writer, Readers) {
  const book = new Writer.Workbook();
  const sheet = book.addWorksheet('Fonts');
  const shared = { name: 'Live', size: 12, color: { argb: 'FF112233' } };
  const first = sheet.getCell('A1');
  const second = sheet.getCell('B1');
  first.font = shared;
  second.font = shared;
  assert.equal(first.font, shared);
  assert.equal(second.font, shared);
  shared.size = 20; // README Fonts example mutates the caller object after assignment.
  shared.bold = true;
  shared.color.argb = '80123456';
  assert.equal(first.font.size, 20);
  assert.equal(second.font.bold, true);
  assert.equal(first.font.color.argb, '80123456');
  const replacement = { name: 'Replacement', size: 9 };
  first.font = replacement;
  replacement.size = 10;
  assert.equal(first.font, replacement);
  assert.equal(first.font.size, 10);
  assert.equal(second.font.size, 20);

  // Row and column setters update cells that already exist.
  const rowCell = sheet.getCell('C2');
  const colCell = sheet.getCell('D3');
  colCell.value = 'column';
  const rowFont = { name: 'Row', size: 12 },
    columnFont = { name: 'Column', size: 12 };
  sheet.getRow(2).font = rowFont;
  sheet.getColumn(4).font = columnFont;
  rowFont.size = 14;
  columnFont.size = 15;
  assert.equal(rowCell.font, rowFont);
  assert.equal(sheet.getCell('G2').font, rowFont);
  assert.equal(sheet.getCell('D4').font, columnFont);
  assert.deepEqual(snapshot(rowCell), { name: 'Row', size: 14 });
  assert.equal(colCell.font, columnFont);

  // Merged cells expose the master cell's live font.
  sheet.mergeCells('E1:F1');
  const master = sheet.getCell('E1');
  const merged = sheet.getCell('F1');
  const mergedFont = { name: 'Merged', size: 11 };
  master.font = mergedFont;
  assert.equal(merged.font, master.font);
  mergedFont.size = 18;
  assert.equal(merged.font.size, 18);

  const bytes = await book.xlsx.writeBuffer();
  for (const Reader of Readers) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    const out = copy.getWorksheet('Fonts');
    assert.deepEqual(snapshot(out.getCell('A1')), { name: 'Replacement', size: 10 });
    assert.deepEqual(snapshot(out.getCell('B1')), {
      name: 'Live',
      size: 20,
      bold: true,
      color: { argb: '80123456' },
    });
    assert.deepEqual(snapshot(out.getCell('C2')), { name: 'Row', size: 14 });
    assert.deepEqual(snapshot(out.getCell('D3')), { name: 'Column', size: 15 });
    assert.deepEqual(snapshot(out.getCell('E1')), { name: 'Merged', size: 18 });
    assert.deepEqual(snapshot(out.getCell('F1')), { name: 'Merged', size: 18 });
  }
}

async function exerciseStreaming(Writer, Readers) {
  const book = new Writer.stream.xlsx.WorkbookWriter({ useStyles: true });
  const sheet = book.addWorksheet('Fonts');
  const font = { name: 'BeforeCommit', size: 12, color: { argb: 'FF010203' } };
  const row = sheet.addRow(['committed']);
  row.getCell(1).font = font;
  font.size = 20;
  font.color.argb = 'FFABCDEF';
  assert.equal(row.getCell(1).font.size, 20);
  row.commit();
  font.size = 30;
  font.color.argb = 'FF998877';
  assert.equal(row.getCell(1).font.size, 30);
  await book.commit();
  const bytes = book.stream.read();
  for (const Reader of Readers) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    assert.deepEqual(snapshot(copy.getWorksheet('Fonts').getCell('A1')), {
      name: 'BeforeCommit',
      size: 20,
      color: { argb: 'FFABCDEF' },
    });
  }
}

for (const Writer of libraries) {
  await exercise(Writer, libraries);
  await exerciseStreaming(Writer, libraries);
}
console.log(`Verified live font mutation and ${libraries.length ** 2 * 2} workbook transfers`);
