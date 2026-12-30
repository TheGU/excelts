// Compare duplicateRow style sharing and inherited-row controls with ExcelJS 4.4.0.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [['ExcelJS', ExcelJS]];
if (!referenceOnly) libraries.push(['ExcelTS', (await import('@thegu/excelts')).default]);

async function duplicateCase([name, Writer], insert) {
  // An ExcelJS setter changes every cell that shares the style object. In
  // ExcelTS it changes its own cell, and only edits of the object are shared.
  const copiedFormat = name === 'ExcelJS' ? '0.0000' : '0.00';
  const book = new Writer.Workbook();
  const sheet = book.addWorksheet('Duplicate');
  const source = sheet.getRow(1);
  source.height = 27;
  source.style = { font: { name: 'Arial', size: 12 } };
  source.getCell(1).value = 'source';
  source.getCell(1).font = { name: 'Arial', size: 10 };
  source.getCell(1).numFmt = '0.00';
  source.getCell(2).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFF0000' } };
  source.getCell(3).numFmt = '0.000'; // formatted blank
  sheet.duplicateRow(1, 2, insert);
  const copies = [sheet.getRow(2), sheet.getRow(3)];
  const actualSource = sheet.getRow(1);
  for (const [i, row] of copies.entries()) {
    assert.equal(row.style, actualSource.style, `${name}: row ${row.number} style identity`);
    for (const col of [1, 2, 3])
      assert.equal(
        row.getCell(col).style,
        actualSource.getCell(col).style,
        `${name}: cell style identity ${i + 1},${col}`,
      );
    row.getCell(1).value = `copy-${i + 1}`;
  }
  copies[1].style.font.size = 15;
  assert.equal(source.font.size, 15);
  assert.equal(copies[0].font.size, 15);
  actualSource.getCell(1).font.size = 18;
  actualSource.getCell(1).numFmt = '0.0000';
  assert.equal(actualSource.getCell(1).numFmt, '0.0000');
  for (const row of copies) {
    assert.equal(row.getCell(1).font.size, 18, `${name}: live font edit`);
    assert.equal(row.getCell(1).numFmt, copiedFormat, `${name}: numFmt setter`);
  }
  copies[0].getCell(1).style = structuredClone(copies[0].getCell(1).style);
  actualSource.getCell(1).font.size = 20;
  assert.equal(
    copies[0].getCell(1).font.size,
    18,
    `${name}: whole-style replacement detaches copy`,
  );
  assert.equal(copies[1].getCell(1).font.size, 20, `${name}: other copy remains shared`);
  assert.equal(copies[0].getCell(3).value, null, `${name}: formatted blank value`);
  assert.equal(copies[0].getCell(3).numFmt, '0.000', `${name}: formatted blank style`);

  const bytes = await book.xlsx.writeBuffer();
  for (const [readerName, Reader] of libraries) {
    const loaded = await new Reader.Workbook().xlsx.load(bytes);
    const out = loaded.getWorksheet('Duplicate');
    const sourceRow = out.getRow(1);
    const outCopies = [out.getRow(2), out.getRow(3)];
    assert.equal(outCopies[0].getCell(1).font.size, 18, `${name}: ${readerName} detached font`);
    assert.equal(sourceRow.getCell(1).value, 'source', `${name}: ${readerName} source value`);
    assert.equal(
      outCopies[0].getCell(1).value,
      'copy-1',
      `${name}: ${readerName} first independent value`,
    );
    assert.equal(
      outCopies[1].getCell(1).value,
      'copy-2',
      `${name}: ${readerName} second independent value`,
    );
    assert.equal(outCopies[1].getCell(1).font.size, 20, `${name}: ${readerName} shared live font`);
    assert.equal(outCopies[0].getCell(1).font.size, 18, `${name}: ${readerName} detached style`);
    assert.equal(
      outCopies[1].getCell(1).numFmt,
      copiedFormat,
      `${name}: ${readerName} numFmt setter`,
    );
    assert.equal(sourceRow.getCell(1).numFmt, '0.0000', `${name}: ${readerName} source numFmt`);
    assert.equal(outCopies[0].getCell(3).value, null, `${name}: ${readerName} blank value`);
    assert.equal(outCopies[0].getCell(3).numFmt, '0.000', `${name}: ${readerName} blank format`);
  }
}

async function inheritanceCase([name, Writer]) {
  const book = new Writer.Workbook();
  const sheet = book.addWorksheet('Inherited');
  const template = sheet.addRow(['template']);
  template.getCell(1).font = { size: 11 };
  const added = sheet.addRow(['added'], 'i');
  const inserted = sheet.insertRow(2, ['inserted'], 'i');
  assert.notEqual(
    added.getCell(1).style,
    template.getCell(1).style,
    `${name}: addRow i independent style`,
  );
  assert.notEqual(
    inserted.getCell(1).style,
    template.getCell(1).style,
    `${name}: insertRow i independent style`,
  );
  template.getCell(1).font.size = 16;
  assert.equal(added.getCell(1).font.size, 11, `${name}: addRow i does not share later edit`);
  assert.equal(inserted.getCell(1).font.size, 11, `${name}: insertRow i does not share later edit`);
  const bytes = await book.xlsx.writeBuffer();
  for (const [readerName, Reader] of libraries) {
    const out = (await new Reader.Workbook().xlsx.load(bytes)).getWorksheet('Inherited');
    assert.equal(
      out.getRow(2).getCell(1).font.size,
      11,
      `${name}: ${readerName} inserted inherited style`,
    );
    assert.equal(
      out.getRow(3).getCell(1).font.size,
      11,
      `${name}: ${readerName} added inherited style`,
    );
  }
}

for (const library of libraries) {
  for (const insert of [false, true]) await duplicateCase(library, insert);
  await inheritanceCase(library);
}
console.log(
  `Verified duplicateRow style sharing and inheritance across ${libraries.length ** 2} writer/reader pairs`,
);
