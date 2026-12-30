// Differential coverage for note settings that ExcelJS drops on single runs.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import * as ExcelTS from '@thegu/excelts';

if (!process.argv[2]) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(process.argv[2], 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = process.argv.includes('--reference') ? [ExcelJS] : [ExcelJS, ExcelTS];
const edits = ['oneCells', 'twoCells', 'absolute'];
const changes = [
  ['default', {}],
  ['inset', { margins: { inset: [0.21, 0.32, 0.43, 0.54] } }],
  ['custom mode', { margins: { insetmode: 'custom' } }],
  ['locked', { protection: { locked: 'False' } }],
  ['lockText', { protection: { lockText: 'False' } }],
];
const defaults = {
  margins: { insetmode: 'auto', inset: [0.13, 0.13, 0.25, 0.25] },
  protection: { locked: 'True', lockText: 'True' },
  editAs: 'absolute',
};

const cases = [];
for (const [label, change] of changes) {
  for (const texts of [[{ text: label + ' one' }], [{ text: label + ' ' }, { text: 'two' }]]) {
    for (const editAs of edits) {
      const name = [label, texts.length, editAs].join('/');
      const input = { texts, ...change, ...(editAs === 'absolute' ? {} : { editAs }) };
      const expected = {
        texts,
        editAs,
        margins: { ...defaults.margins, ...change.margins },
        protection: { ...defaults.protection, ...change.protection },
      };
      cases.push({ name, input, expected, standard: label === 'default' && editAs === 'absolute' });
    }
  }
}
assert.equal(cases.length, 30);

function check(sheet, hasExcelJSRead) {
  for (const [i, { name, expected, standard }] of cases.entries()) {
    const cell = sheet.getCell(i + 1, 1);
    assert.equal(cell.value, name);
    const actual = cell.note;
    if (expected.texts.length === 1 && (standard || hasExcelJSRead)) {
      assert.equal(actual, expected.texts[0].text, name);
    } else {
      const { texts, margins, protection, editAs } = actual;
      assert.deepEqual({ texts, margins, protection, editAs }, expected, name);
    }
  }
}

let firstReads = 0,
  secondReads = 0;
for (const writer of libraries) {
  for (const streaming of [false, true]) {
    const book = streaming ? new writer.stream.xlsx.WorkbookWriter() : new writer.Workbook();
    const sheet = book.addWorksheet('Notes');
    for (const [i, { name, input }] of cases.entries()) {
      const cell = sheet.getCell(i + 1, 1);
      cell.value = name;
      cell.note = structuredClone(input);
    }
    if (streaming) await book.commit();
    const bytes = streaming ? book.stream.read() : await book.xlsx.writeBuffer();
    for (const reader of libraries) {
      const first = await new reader.Workbook().xlsx.load(bytes);
      check(first.getWorksheet('Notes'), reader === ExcelJS);
      firstReads++;
      const saved = await first.xlsx.writeBuffer();
      for (const next of libraries) {
        const second = await new next.Workbook().xlsx.load(saved);
        check(second.getWorksheet('Notes'), reader === ExcelJS || next === ExcelJS);
        secondReads++;
      }
    }
  }
}
assert.equal(firstReads, 2 * libraries.length ** 2);
assert.equal(secondReads, 2 * libraries.length ** 3);
console.log(
  `Verified ${cases.length} note settings across ${firstReads} first reads and ${secondReads} second reads`,
);
