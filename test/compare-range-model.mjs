// Compare worksheet dimension models with ExcelJS 4.4.0.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { Readable } from 'node:stream';
import { metadataFirst } from './reader-fixture.mjs';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!referenceOnly) libraries.push(await import('@thegu/excelts'));

function snapshot(dimensions) {
  return { model: structuredClone(dimensions.model), range: dimensions.range };
}

function editableRange(Writer) {
  const book = new Writer.Workbook();
  const sheet = book.addWorksheet('Coordinates');
  const empty = snapshot(sheet.dimensions);
  sheet.getCell('C2').value = 'start';
  sheet.getCell('F7').value = 'end';
  const range = sheet.dimensions;
  const populated = snapshot(range);
  range.expandToAddress('H9');
  range.sheetName = 'Edited Tab';
  const edited = snapshot(range);
  range.model.left = 4;
  range.model.sheetName = 'Direct Edit';
  const direct = snapshot(range);
  range.setTLBR(2, 2, 4, 5, 'Replacement');
  const set = snapshot(range);
  range.model = { top: 3, left: 4, bottom: 8, right: 9, sheetName: 'Assigned' };
  const assigned = snapshot(range);
  return { empty, populated, edited, direct, set, assigned };
}

const wanted = {
  empty: { model: { top: 0, left: 0, bottom: 0, right: 0 }, range: 'A1:A1' },
  populated: { model: { top: 2, left: 3, bottom: 7, right: 6 }, range: 'C2:F7' },
  edited: {
    model: { top: 2, left: 3, bottom: 9, right: 8, sheetName: 'Edited Tab' },
    range: "'Edited Tab'!C2:H9",
  },
  direct: {
    model: { top: 2, left: 4, bottom: 9, right: 8, sheetName: 'Direct Edit' },
    range: "'Direct Edit'!D2:H9",
  },
  set: {
    model: { top: 2, left: 2, bottom: 4, right: 5, sheetName: 'Replacement' },
    range: 'Replacement!B2:E4',
  },
  assigned: {
    model: { top: 3, left: 4, bottom: 8, right: 9, sheetName: 'Assigned' },
    range: 'Assigned!D3:I8',
  },
};

for (const Writer of libraries) {
  assert.deepEqual(editableRange(Writer), wanted);

  const book = new Writer.Workbook();
  const first = book.addWorksheet('First');
  const second = book.addWorksheet('Second');
  const firstRange = first.dimensions;
  const secondRange = second.dimensions;
  firstRange.setTLBR(1, 1, 3, 3, 'First');
  assert.deepEqual(second.dimensions.model, { top: 0, left: 0, bottom: 0, right: 0 });
  secondRange.model = { top: 4, left: 5, bottom: 6, right: 7, sheetName: 'Second' };
  assert.equal(firstRange.range, 'First!A1:C3');
  assert.equal(secondRange.range, 'Second!E4:G6');
  assert.equal(
    first.dimensions.range,
    'A1:A1',
    'worksheet dimensions are fresh calculated snapshots',
  );
  assert.equal(
    second.dimensions.range,
    'A1:A1',
    'editing one snapshot does not affect the worksheet',
  );

  const data = book.addWorksheet('Data');
  data.getCell('C2').value = 'first';
  data.getCell('F7').value = 'last';
  const bytes = await book.xlsx.writeBuffer();
  const ordered = metadataFirst(bytes);
  for (const Reader of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    assert.deepEqual(snapshot(copy.getWorksheet('First').dimensions), wanted.empty);
    assert.deepEqual(snapshot(copy.getWorksheet('Second').dimensions), wanted.empty);
    assert.deepEqual(snapshot(copy.getWorksheet('Data').dimensions), wanted.populated);
    for (const input of Reader === ExcelJS ? [ordered] : [bytes, ordered]) {
      const stream = new Reader.stream.xlsx.WorkbookReader(Readable.from([input]));
      const observed = [];
      const names = [];
      for await (const sheet of stream) {
        names.push(sheet.name);
        const extent = sheet.dimensions;
        const model = extent.model;
        assert.deepEqual(snapshot(extent), wanted.empty);
        for await (const row of sheet) observed.push(row.number);
        assert.equal(sheet.dimensions.model, model);
        assert.deepEqual(snapshot(extent), sheet.name === 'Data' ? wanted.populated : wanted.empty);
      }
      assert.deepEqual(names, ['First', 'Second', 'Data']);
      assert.deepEqual(observed, [2, 7]);
    }
  }
}

console.log(
  `Matched live dimensions and independent snapshots in ${libraries.length ** 2} document and stream reader pairs`,
);
