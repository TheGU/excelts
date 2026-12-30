#!/usr/bin/env node
// Compare worksheet and row lookups while merged followers are active.
// Usage: node test/compare-active-merge-lookups.mjs /tmp/excelts-reference [--reference]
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

const shapes = [
  { name: 'rectangle', range: 'B2:D4', followers: ['C3', 'D2', 'B4'] },
  { name: 'horizontal', range: 'B2:D2', followers: ['C2', 'D2'] },
  { name: 'vertical', range: 'B2:B4', followers: ['B3', 'B4'] },
];

function capture(Writer, shape, withoutStyle, populated, visit) {
  const sheet = new Writer.Workbook().addWorksheet('Merged');
  if (populated) sheet.getCell('B2').value = 'master';
  if (visit) for (const address of shape.followers) sheet.getCell(address);
  sheet[withoutStyle ? 'mergeCellsWithoutStyle' : 'mergeCells'](shape.range);
  const last = sheet.lastRow;
  const rows = sheet.findRows(1, 4);
  const positions = ['B2', 'C2', 'B3', 'C3', 'B4', 'D4', 'E4'].map((address) => {
    const column = address.charCodeAt(0) - 64;
    const number = Number(address[1]);
    const row = sheet.findRow(number);
    const rowCell = row?.findCell(column);
    const cell = sheet.findCell(address);
    assert.equal(row, rows[number - 1]);
    assert.equal(rowCell, cell);
    assert.equal(sheet.findCell(number, column), cell);
    if (row) assert.equal(row, sheet.getRow(number));
    if (cell) {
      assert.equal(cell, sheet.getCell(address));
      assert.equal(cell, row.getCell(column));
    }
    return [address, cell?.master.address, cell?.value, cell?.type];
  });
  assert.equal(last, sheet.getRow(last.number));
  assert.equal(sheet.findRow(1), undefined);
  assert.equal(sheet.findCell('A1'), undefined);
  const held = sheet.findCell(shape.followers[0]);
  assert.equal(held.master.address, 'B2');
  held.value = 'edited';
  assert.equal(sheet.getCell('B2').value, 'edited');
  sheet.unMergeCells(shape.range);
  assert.equal(sheet.findCell(held.address), held);
  assert.equal(held.master, held);
  assert.equal(held.value, null);
  sheet.mergeCells(shape.range);
  assert.equal(sheet.findCell(held.address), held);
  assert.equal(held.value, 'edited');
  return { last: last.number, rows: rows.map((row) => row.number), positions };
}

for (const [shape, withoutStyle, populated, visit] of shapes.flatMap((s) =>
  [false, true].flatMap((withoutStyle) =>
    [false, true].flatMap((populated) =>
      [false, true].map((visit) => [s, withoutStyle, populated, visit]),
    ),
  ),
)) {
  const reference = capture(ExcelJS, shape, withoutStyle, populated, visit);
  if (ExcelTS)
    assert.deepEqual(
      capture(ExcelTS, shape, withoutStyle, populated, visit),
      reference,
      `${shape.name} withoutStyle=${withoutStyle} populated=${populated} visit=${visit}`,
    );
}

function setup(book) {
  const sheet = book.addWorksheet('Merged');
  sheet.getCell('B2').value = 'master';
  sheet.mergeCells('B2:D4');
  return sheet;
}

function check(book) {
  const sheet = book.getWorksheet('Merged');
  assert.equal(sheet.lastRow.number, 4);
  assert.deepEqual(
    sheet.findRows(2, 3).map((row) => row.number),
    [2, 3, 4],
  );
  for (const address of ['B2', 'C3', 'D4']) {
    const cell = sheet.findCell(address);
    assert.equal(cell.master.address, 'B2');
    assert.equal(cell.value, 'master');
    assert.equal(sheet.findRow(cell.row).findCell(cell.col), cell);
    assert.equal(sheet.getCell(address), cell);
  }
}

async function save(Writer, streaming) {
  if (!streaming) {
    const book = new Writer.Workbook();
    setup(book);
    check(book);
    return book.xlsx.writeBuffer();
  }
  const book = new Writer.stream.xlsx.WorkbookWriter();
  const sheet = setup(book);
  assert.equal(sheet.lastRow.number, 4);
  const third = sheet.findRow(3);
  const cell = third.findCell(3);
  assert.equal(cell.master.address, 'B2');
  assert.equal(third, sheet.getRow(3));
  // ExcelJS's writer has no findRows and misses the address in findCell.
  if (Writer === ExcelJS) {
    assert.equal(sheet.findRows, undefined);
    assert.equal(sheet.findCell('C3'), undefined);
  } else {
    assert.equal(sheet.findRows(2, 3)[1], third);
    assert.equal(sheet.findCell('C3'), cell);
  }
  third.commit();
  assert.equal(sheet.findRow(3), undefined);
  assert.equal(sheet.findCell('C3'), undefined);
  assert.throws(() => sheet.getRow(3), /committed/i);
  assert.equal(sheet.lastRow.number, 4);
  await book.commit();
  return book.stream.read();
}

let copies = 0,
  transfers = 0,
  reads = 0;
for (const Writer of libraries) {
  for (const Reader of libraries) {
    const book = new Writer.Workbook();
    setup(book);
    const model = book.model;
    // ExcelJS emits merges but its setter reads mergeCells. Adapt only its
    // self-copy. Both cross-library transfers use the raw model.
    if (Writer === ExcelJS && Reader === ExcelJS)
      model.worksheets[0].mergeCells = model.worksheets[0].merges;
    const copy = new Reader.Workbook();
    copy.model = model;
    check(copy);
    copies++;
  }
  for (const streaming of [false, true]) {
    const bytes = await save(Writer, streaming);
    for (const Reader of libraries) {
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      check(loaded);
      transfers++;
      const second = await loaded.xlsx.writeBuffer();
      for (const Next of libraries) {
        check(await new Next.Workbook().xlsx.load(second));
        reads++;
      }
    }
  }
}
console.log(
  `Verified 24 active merge lookups, ${copies} model copies, ${transfers} transfers and ${reads} second reads`,
);
