#!/usr/bin/env node
// Compare shared rich note edits across document and streaming XLSX transfers.
// Usage: node test/compare-note-edits.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const refPath = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!refPath) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(refPath, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

function initialNote() {
  return {
    texts: [
      { text: 'First', font: { bold: false, color: { argb: 'FFFF0000' } } },
      { text: ' second', font: { italic: true, color: { argb: 'FF0000FF' } } },
    ],
    margins: { insetmode: 'custom', inset: [0.1, 0.2, 0.3, 0.4] },
    protection: { locked: 'True', lockText: 'False' },
    editAs: 'twoCells',
  };
}

function expectedNote() {
  return {
    texts: [
      { text: 'First edited', font: { bold: true, color: { argb: 'FF118855' } } },
      { text: ' second', font: { italic: true, color: { argb: 'FF0000FF' } } },
      { text: ' appended', font: { underline: true, color: { argb: 'FFAA5500' } } },
    ],
    margins: { insetmode: 'custom', inset: [0.5, 0.6, 0.7, 0.8] },
    protection: { locked: 'False', lockText: 'True' },
    editAs: 'twoCells',
  };
}

function inspect(cell) {
  const { texts, margins, protection, editAs } = cell.note;
  assert.deepEqual({ texts, margins, protection, editAs }, expectedNote());
}

function makeBook(Lib, streaming) {
  const book = streaming ? new Lib.stream.xlsx.WorkbookWriter() : new Lib.Workbook();
  const sheet = book.addWorksheet('Notes');
  sheet.addRow([11, 22]);
  const shared = initialNote();
  sheet.getCell('A1').note = shared;
  sheet.getCell('B1').note = shared;
  assert.equal(sheet.getCell('A1').note, shared);
  const note = sheet.getCell('A1').note;
  note.texts[0].text = 'First edited';
  note.texts[0].font.bold = true;
  note.texts[0].font.color.argb = 'FF118855';
  note.texts.push({ text: ' appended', font: { underline: true, color: { argb: 'FFAA5500' } } });
  note.margins.inset.splice(0, 4, 0.5, 0.6, 0.7, 0.8);
  note.protection.locked = 'False';
  note.protection.lockText = 'True';
  assert.equal(sheet.getCell('B1').note, note);
  inspect(sheet.getCell('B1'));
  if (streaming) sheet.commit();
  return { book, streaming };
}

async function bytesOf(state) {
  if (state.streaming) {
    await state.book.commit();
    return state.book.stream.read();
  }
  return state.book.xlsx.writeBuffer();
}

for (const Writer of libraries) {
  for (const streaming of [false, true]) {
    const bytes = await bytesOf(makeBook(Writer, streaming));
    for (const Reader of libraries) {
      const copy = await new Reader.Workbook().xlsx.load(bytes);
      const sheet = copy.getWorksheet('Notes');
      assert.equal(sheet.getCell('A1').value, 11);
      assert.equal(sheet.getCell('B1').value, 22);
      inspect(sheet.getCell('A1'));
      inspect(sheet.getCell('B1'));
      // Loaded notes remain editable, and a later document save preserves nested edits.
      const loaded = sheet.getCell('A1').note;
      loaded.texts[1].text = ' second edited';
      loaded.texts[1].font.color.argb = 'FF663399';
      loaded.margins.inset[2] = 0.9;
      const secondExpected = expectedNote();
      secondExpected.texts[1].text = ' second edited';
      secondExpected.texts[1].font.color.argb = 'FF663399';
      secondExpected.margins.inset[2] = 0.9;
      const savedAgain = await copy.xlsx.writeBuffer();
      for (const SecondReader of libraries) {
        const finalBook = await new SecondReader.Workbook().xlsx.load(savedAgain);
        for (const address of ['A1', 'B1']) {
          const { texts, margins, protection, editAs } = finalBook
            .getWorksheet('Notes')
            .getCell(address).note;
          assert.deepEqual(
            { texts, margins, protection, editAs },
            address === 'A1' ? secondExpected : expectedNote(),
          );
        }
      }
    }
  }
}
console.log(
  `Verified shared note edits across ${libraries.length ** 2 * 2} writer-reader cases and ${libraries.length ** 3 * 2} second document saves`,
);
