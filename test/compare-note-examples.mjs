// ExcelJS 4.4.0 README, Cell Comments, Margins, Protection and EditAs.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { unzipSync } from 'fflate';
import * as ExcelTS from 'excelts';
import { addExampleNotes, exampleNote } from './note-examples.mjs';

if (!process.argv[2]) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(process.argv[2], 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS, ExcelTS];
const modes = ['twoCells', 'oneCells', 'absolute'];

function check(sheet, absent = false) {
  assert.equal(sheet.getCell('A1').note, absent ? undefined : 'Hello, ExcelJS!');
  for (const [i, mode] of modes.entries()) {
    const note = sheet.getCell(1, i + 2).note;
    if (absent) {
      assert.equal(note, undefined);
      continue;
    }
    // ExcelJS may expose its additional, generated VML anchor after loading.
    const { texts, margins, protection, editAs } = note;
    const expected = exampleNote();
    expected.editAs = mode;
    expected.protection.locked = 'False';
    assert.deepEqual({ texts, margins, protection, editAs }, expected);
  }
}

for (const writer of libraries) {
  for (const streaming of [false, true]) {
    const book = streaming ? new writer.stream.xlsx.WorkbookWriter() : new writer.Workbook();
    for (const populated of [false, true]) {
      const sheet = book.addWorksheet(populated ? 'Values' : 'Blank');
      if (populated) sheet.addRow([1, 2, 3, 4]);
      addExampleNotes(sheet);
      for (const [i, mode] of modes.entries()) {
        if (!i) continue;
        const cell = sheet.getCell(1, i + 2);
        const original = exampleNote();
        cell.note = original;
        const handle = cell.note;
        assert.equal(handle === original, writer === ExcelJS);
        handle.protection = { locked: 'False', lockText: 'False' };
        handle.editAs = mode;
        assert.equal(handle, cell.note);
      }
      check(sheet);
      if (streaming) sheet.commit();
    }
    if (streaming) await book.commit();
    const bytes = streaming ? book.stream.read() : await book.xlsx.writeBuffer();
    const omitted = streaming && writer === ExcelJS;
    const files = unzipSync(bytes);
    assert.equal('xl/comments1.xml' in files, !omitted);
    assert.equal('xl/drawings/vmlDrawing1.vml' in files, !omitted);
    for (const reader of libraries) {
      const copy = await new reader.Workbook().xlsx.load(bytes);
      check(copy.getWorksheet('Values'));
      check(copy.getWorksheet('Blank'), omitted || reader === ExcelJS);
    }
  }
}
console.log(
  'Checked the four Cell Comments blocks, eight rich runs, three anchor modes and blank-cell behavior',
);
