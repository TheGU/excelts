#!/usr/bin/env node
// Compare standalone row models while worksheet merges are active.
// Usage: node test/compare-row-merge-models.mjs /tmp/excelts-reference [--reference]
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

const fields = ['address', 'type', 'master', 'value', 'style'];
function normalized(model) {
  return {
    number: model?.number,
    min: model?.min,
    max: model?.max,
    cells: (model?.cells ?? []).map((cell) => {
      const record = Object.fromEntries(fields.map((key) => [key, cell[key]]));
      // ExcelJS emits null and ExcelTS may omit an empty value on a merge record.
      if (record.value == null) record.value = null;
      return record;
    }),
  };
}

function source(Writer, method, populated, visit) {
  const sheet = new Writer.Workbook().addWorksheet('Merged');
  if (populated) {
    const master = sheet.getCell('B2');
    master.value = 'master';
    master.style = { font: { bold: true }, alignment: { vertical: 'middle' } };
  }
  if (visit) for (const address of ['C2', 'C3', 'D4']) sheet.getCell(address);
  sheet[method]('B2:D4');
  return sheet;
}

let assignments = 0;
function checkAssignment(model, expected, label) {
  for (const Reader of libraries) {
    const row = new Reader.Workbook().addWorksheet().getRow(model.number);
    row.model = model;
    assert.deepEqual(normalized(row.model), normalized(expected), label);
    assignments++;
  }
}

for (const Writer of libraries) {
  const sheet = new Writer.Workbook().addWorksheet();
  const master = sheet.getCell('B2');
  master.value = 'link';
  sheet.getCell('C2').merge(master);
  sheet.getCell('D2').merge(master);
  const model = sheet.getRow(2).model;
  assert.deepEqual(
    model.cells.map((c) => [c.address, c.master]),
    [
      ['B2', undefined],
      ['C2', 'B2'],
      ['D2', 'B2'],
    ],
  );
  const plain = new ExcelJS.Workbook().addWorksheet().getRow(2);
  plain.getCell(2).value = 'link';
  checkAssignment(model, plain.model, 'direct links');
}

for (const method of ['mergeCells', 'mergeCellsWithoutStyle']) {
  for (const populated of [false, true]) {
    for (const visit of [false, true]) {
      const sheets = libraries.map((Writer) => source(Writer, method, populated, visit));
      for (const released of [false, true]) {
        if (released) for (const sheet of sheets) sheet.unMergeCells('B2:D4');
        for (const n of [2, 3, 4]) {
          const label = `${method} populated=${populated} visit=${visit} released=${released} row=${n}`;
          const reference = sheets[0].getRow(n).model;
          const expected = new ExcelJS.Workbook().addWorksheet().getRow(n);
          expected.model = reference;
          assert.equal(expected.cellCount, released ? 4 : n === 2 ? 2 : 0);
          for (const sheet of sheets) {
            const model = sheet.getRow(n).model;
            assert.deepEqual(normalized(model), normalized(reference), label);
            checkAssignment(model, expected.model, label);
            assert.deepEqual(normalized(sheet.getRow(n).model), normalized(model), label);
          }
        }
      }
    }
  }
}

function setup(book) {
  const sheet = book.addWorksheet('Merged');
  sheet.getCell('B2').value = 'master';
  sheet.getCell('B2').style = { font: { bold: true } };
  sheet.mergeCells('B2:D4');
  return sheet;
}
function check(sheet) {
  for (const address of ['B2', 'C3', 'D4']) {
    const cell = sheet.getCell(address);
    assert.equal(cell.master.address, 'B2');
    assert.equal(cell.value, 'master');
  }
}
function checkRowModels(sheet, label) {
  for (const number of [2, 3, 4]) {
    const model = normalized(sheet.getRow(number).model);
    assert.equal(model.number, number, `${label}: row ${number} number`);
    assert.equal(model.min, 2, `${label}: row ${number} min`);
    assert.equal(model.max, 4, `${label}: row ${number} max`);
    assert.deepEqual(
      model.cells.map(({ address, type, master, value }) => ({ address, type, master, value })),
      [2, 3, 4].map((column) => ({
        address: `${String.fromCharCode(64 + column)}${number}`,
        type: number === 2 && column === 2 ? 3 : 1,
        master: number === 2 && column === 2 ? undefined : 'B2',
        value: number === 2 && column === 2 ? 'master' : null,
      })),
      `${label}: row ${number} cells`,
    );
  }
}
async function save(Writer, streaming) {
  if (!streaming) {
    const book = new Writer.Workbook();
    setup(book);
    return book.xlsx.writeBuffer();
  }
  const book = new Writer.stream.xlsx.WorkbookWriter();
  const sheet = setup(book);
  sheet.getRow(2).commit();
  sheet.getRow(3).commit();
  await book.commit();
  return book.stream.read();
}

let copies = 0,
  transfers = 0,
  reads = 0;
for (const Writer of libraries) {
  for (const Reader of libraries) {
    const source = new Writer.Workbook();
    setup(source);
    const model = source.model;
    if (Writer === ExcelJS && Reader === ExcelJS)
      model.worksheets[0].mergeCells = model.worksheets[0].merges;
    const copy = new Reader.Workbook();
    copy.model = model;
    checkRowModels(copy.getWorksheet('Merged'), 'model copy');
    check(copy.getWorksheet('Merged'));
    copies++;
  }
  for (const streaming of [false, true]) {
    const bytes = await save(Writer, streaming);
    for (const Reader of libraries) {
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      checkRowModels(loaded.getWorksheet('Merged'), 'first read');
      check(loaded.getWorksheet('Merged'));
      transfers++;
      const second = await loaded.xlsx.writeBuffer();
      for (const Next of libraries) {
        const reloaded = await new Next.Workbook().xlsx.load(second);
        checkRowModels(reloaded.getWorksheet('Merged'), 'second read');
        check(reloaded.getWorksheet('Merged'));
        reads++;
      }
    }
  }
}
console.log(
  `Verified 48 standalone row models, ${assignments} row assignments, ${copies} model copies, ${transfers} transfers and ${reads} second reads`,
);
