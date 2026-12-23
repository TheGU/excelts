#!/usr/bin/env node
// Compare cleared cell positions after public ExcelJS merge and unmerge operations.
// Usage: node test/compare-unmerge-positions.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('excelts')).default;
const libraries = ExcelTS
  ? [
      ['ExcelJS', ExcelJS],
      ['ExcelTS', ExcelTS],
    ]
  : [['ExcelJS', ExcelJS]];

const cases = [
  { name: 'rectangle', merge: 'G1:J2', clear: 'G1:J2' },
  { name: 'offset', merge: 'G1:J2', clear: 'G1' },
  { name: 'horizontal', merge: 'G1:J1', clear: 'G1:J1' },
  { name: 'vertical', merge: 'G1:G2', clear: 'G1:G2' },
  { name: 'partial', merge: 'G1:J2', clear: 'H1:I2' },
];

function observe(Writer, testCase, options) {
  const sheet = new Writer.Workbook().addWorksheet('Positions');
  if (options.value) sheet.getCell('G1').value = 'master';
  if (options.visited) {
    for (const address of ['J1', 'G2', 'J2']) sheet.getCell(address);
  }
  sheet[options.withoutStyle ? 'mergeCellsWithoutStyle' : 'mergeCells'](testCase.merge);
  sheet.unMergeCells(testCase.clear);
  const rows = [1, 2].map((number) => {
    const row = sheet.findRow(number);
    return {
      exists: row !== undefined,
      cellCount: row?.cellCount ?? 0,
      actualCellCount: row?.actualCellCount ?? 0,
      positions: Array.from({ length: 10 }, (_, index) => {
        const cell = row?.findCell(index + 1);
        return cell
          ? { address: cell.address, value: cell.value, master: cell.master?.address }
          : null;
      }),
    };
  });
  return {
    columnCount: sheet.columnCount,
    actualColumnCount: sheet.actualColumnCount,
    rowCount: sheet.rowCount,
    actualRowCount: sheet.actualRowCount,
    rows,
  };
}

const configurations = [];
for (const testCase of cases) {
  for (const withoutStyle of [false, true]) {
    for (const value of [false, true]) {
      for (const visited of [false, true])
        configurations.push({ testCase, withoutStyle, value, visited });
    }
  }
}

function replacementAndSplice(Writer) {
  const sheet = new Writer.Workbook().addWorksheet('Mutations');
  sheet.getCell('G1').value = 'master';
  sheet.mergeCells('G1:J2');
  sheet.unMergeCells('G1:J2');
  const before = [sheet.columnCount, sheet.actualColumnCount, sheet.rowCount, sheet.actualRowCount];
  sheet.getRow(1).values = ['replacement'];
  const afterReplace = [
    sheet.columnCount,
    sheet.actualColumnCount,
    sheet.rowCount,
    sheet.actualRowCount,
  ];
  sheet.spliceRows(1, 0, ['inserted']);
  const afterSplice = [
    sheet.columnCount,
    sheet.actualColumnCount,
    sheet.rowCount,
    sheet.actualRowCount,
  ];
  return {
    before,
    afterReplace,
    afterSplice,
    found: [1, 2, 3].map((n) => sheet.findRow(n)?.findCell(7)?.value ?? null),
  };
}

const expected = configurations.map(({ testCase, ...options }) =>
  observe(ExcelJS, testCase, options),
);
const mutations = replacementAndSplice(ExcelJS);
if (ExcelTS) {
  configurations.forEach(({ testCase, ...options }, index) => {
    assert.deepEqual(
      observe(ExcelTS, testCase, options),
      expected[index],
      `${testCase.name} ${JSON.stringify(options)}`,
    );
  });
  assert.deepEqual(
    replacementAndSplice(ExcelTS),
    mutations,
    'row replacement and subsequent splice',
  );
}

function editedPositions(Writer, edit) {
  const sheet = new Writer.Workbook().addWorksheet('Positions');
  sheet.getCell('C2').value = 'title';
  sheet.mergeCells('C2:F5');
  sheet.unMergeCells('D4');
  edit(sheet);
  const counts = [sheet.rowCount, sheet.columnCount, sheet.actualRowCount, sheet.actualColumnCount];
  const rows = [];
  for (let n = 1; n <= sheet.rowCount; n++) {
    const row = sheet.findRow(n);
    if (!row) continue;
    const cells = [];
    for (let i = 1; i <= row.cellCount; i++) {
      const cell = row.findCell(i);
      // These are new active followers outside the earlier cleared range.
      if (sheet.hasMerges && i === 2 && (n === 2 || n === 3)) {
        assert.equal(cell !== undefined, Writer === ExcelJS);
        assert.equal(row.getCell(i).master.address, 'B1');
      } else if (cell) cells.push([cell.address, cell.value]);
    }
    rows.push([n, row.cellCount, row.actualCellCount, cells]);
  }
  return { counts, rows };
}

const edits = {
  insertRow: (sheet) => sheet.insertRow(1, ['new']),
  removeRow: (sheet) => sheet.spliceRows(2, 1),
  replaceRow: (sheet) => sheet.spliceRows(3, 1, ['only']),
  insertColumn: (sheet) => sheet.spliceColumns(2, 0, ['new']),
  removeColumn: (sheet) => sheet.spliceColumns(2, 1),
  shiftOneRow: (sheet) => sheet.getRow(4).splice(3, 0, 'new'),
  remerge: (sheet) => sheet.mergeCells('B1:B3'),
};
for (const [label, edit] of Object.entries(edits)) {
  const reference = editedPositions(ExcelJS, edit);
  if (ExcelTS) assert.deepEqual(editedPositions(ExcelTS, edit), reference, label);
}

function copyCheck(book, Reader) {
  const copy = new Reader.Workbook();
  copy.model = book.model;
  const sheet = copy.getWorksheet('Persisted');
  assert.equal(sheet.columnCount, 10);
  assert.equal(sheet.actualColumnCount, 1);
  assert.equal(sheet.rowCount, 2);
  assert.equal(sheet.findRow(2).cellCount, 10);
  assert.equal(sheet.findCell('G1').value, 'master');
  assert.equal(sheet.findCell('J2').value, null);
}

async function write(Writer) {
  const book = new Writer.Workbook();
  const sheet = book.addWorksheet('Persisted');
  sheet.getCell('G1').value = 'master';
  sheet.mergeCells('G1:J2');
  sheet.unMergeCells('G1:J2');
  copyCheck(book, Writer);
  if (Writer === ExcelJS && ExcelTS) copyCheck(book, ExcelTS);
  return book.xlsx.writeBuffer();
}

function checkSaved(book) {
  const sheet = book.getWorksheet('Persisted');
  assert.equal(sheet.columnCount, 7);
  assert.equal(sheet.actualColumnCount, 1);
  assert.equal(sheet.actualRowCount, 1);
  assert.equal(sheet.findRow(1).cellCount, 7);
  assert.equal(sheet.findCell('G1').value, 'master');
  assert.equal(sheet.findCell('J2'), undefined);
  assert.equal(sheet.hasMerges, false);
}

let transfers = 0;
let secondReads = 0;
for (const [writerName, Writer] of libraries) {
  const bytes = await write(Writer);
  for (const [, Reader] of libraries) {
    const loaded = await new Reader.Workbook().xlsx.load(bytes);
    checkSaved(loaded);
    // The ExcelJS writer emits an empty row for unvisited followers.
    // ExcelTS keeps the row implicit so a tall unmerge stays sparse.
    assert.equal(loaded.getWorksheet().rowCount, writerName === 'ExcelJS' ? 2 : 1);
    const second = await loaded.xlsx.writeBuffer();
    for (const [, Next] of libraries) {
      checkSaved(await new Next.Workbook().xlsx.load(second));
      secondReads++;
    }
    transfers++;
  }
}
console.log(
  `Verified ${configurations.length} unmerge observations, ${Object.keys(edits).length} edits, model copies, ${transfers} transfers and ${secondReads} second reads`,
);
