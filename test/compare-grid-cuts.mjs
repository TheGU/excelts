// Compare edits through merges, shared formulas and tables with ExcelJS 4.4.0.
// Usage: node test/compare-grid-cuts.mjs /tmp/excelts-reference
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { unzipSync, strFromU8 } from 'fflate';
import ExcelTS from '@thegu/excelts';

const prefix = process.argv[2];
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const require = createRequire(resolve(prefix, 'package.json'));
assert.equal(require('exceljs/package.json').version, '4.4.0');
const ExcelJS = require('exceljs');

function grid(sheet) {
  for (let row = 1; row <= 6; row++)
    for (let col = 1; col <= 6; col++)
      sheet.getCell(row, col).value = String.fromCharCode(96 + col) + row;
}
const merged = (range) => (sheet) => {
  grid(sheet);
  sheet.mergeCells(range);
};
const filled = (sheet) => {
  grid(sheet);
  sheet.fillFormula('H2:H5', 'A2&B2', ['r2', 'r3', 'r4', 'r5']);
};
const table = (sheet) => {
  sheet.getCell('A1').value = 'title';
  sheet.addTable({
    name: 'Items',
    ref: 'A2',
    columns: [{ name: 'Key' }, { name: 'Units' }],
    rows: [
      ['x', 1],
      ['y', 2],
      ['z', 3],
    ],
  });
};

function values(sheet) {
  const rows = [];
  for (let row = 1; row <= 8; row++) {
    const line = [];
    for (let col = 1; col <= 7; col++) line.push(sheet.getCell(row, col).value ?? '');
    rows.push(line.join(' ').trimEnd());
  }
  while (rows.at(-1) === '') rows.pop();
  return rows;
}
function formulas(sheet) {
  const result = {};
  for (let row = 1; row <= 8; row++) {
    const cell = sheet.getCell(row, 8);
    let text;
    try {
      text = cell.formula;
    } catch {
      text = 'error';
    }
    if (text !== undefined) result[cell.address] = [text, cell.result];
  }
  return result;
}
async function parts(sheet) {
  const files = unzipSync(new Uint8Array(await sheet.workbook.xlsx.writeBuffer()));
  return Object.fromEntries(Object.entries(files).map(([name, data]) => [name, strFromU8(data)]));
}
// ExcelJS rebuilds the ranges only when it writes a file.
const merges = async (sheet) =>
  [...(await parts(sheet))['xl/worksheets/sheet1.xml'].matchAll(/<mergeCell ref="([^"]+)"/g)]
    .map(([, ref]) => ref)
    .sort();
const tableRef = async (sheet) =>
  /<table [^>]*\bref="([^"]+)"/.exec((await parts(sheet))['xl/tables/table1.xml'])?.[1];

// Without a reference entry, both libraries give the expected result.
const cases = [
  {
    name: 'insert below a merge',
    fixture: merged('A2:A5'),
    edit: (s) => s.insertRow(6, ['new']),
    read: merges,
    expected: ['A2:A5'],
  },
  {
    name: 'insert a blank row inside a tall merge',
    fixture: merged('A2:A5'),
    edit: (s) => s.insertRow(4, []),
    read: merges,
    expected: ['A2:A6'],
    // Two rectangles share A3, and the written file does not open again.
    reference: ['A2:A3', 'A3:A6'],
  },
  {
    name: 'insert a blank row inside a block',
    fixture: merged('B2:D4'),
    edit: (s) => s.insertRow(3, []),
    read: merges,
    expected: ['B2:D5'],
    reference: ['B2:D2', 'B3:D5'],
  },
  {
    name: 'delete a row inside a tall merge',
    fixture: merged('A2:A5'),
    edit: (s) => s.spliceRows(4, 1),
    read: merges,
    expected: ['A2:A4'],
    reference: ['A2:A3'],
  },
  {
    name: 'delete the last row of a merge',
    fixture: merged('A2:A5'),
    edit: (s) => s.spliceRows(5, 1),
    read: async (s) => [await merges(s), values(s)],
    expected: [
      ['A2:A4'],
      [
        'a1 b1 c1 d1 e1 f1',
        'a2 b2 c2 d2 e2 f2',
        'a2 b3 c3 d3 e3 f3',
        'a2 b4 c4 d4 e4 f4',
        'a6 b6 c6 d6 e6 f6',
      ],
    ],
  },
  {
    name: 'delete the first row of a merge',
    fixture: merged('A2:A5'),
    edit: (s) => s.spliceRows(2, 1),
    read: async (s) => [await merges(s), s.getCell('A2').value],
    expected: [['A2:A4'], 'a2'],
    reference: [[], 'a2'],
  },
  {
    name: 'delete the first column of a title',
    fixture: merged('A1:F1'),
    edit: (s) => s.spliceColumns(1, 1),
    read: async (s) => [await merges(s), s.getCell('A1').value],
    expected: [['A1:E1'], 'a1'],
    reference: [['A1:F1'], null],
  },
  {
    name: 'copy a row inside a merge',
    fixture: merged('A2:A5'),
    edit: (s) => s.duplicateRow(3, 1, true),
    read: async (s) => [await merges(s), values(s).slice(2, 5)],
    expected: [['A2:A6'], ['a2 b3 c3 d3 e3 f3', 'a2 b3 c3 d3 e3 f3', 'a2 b4 c4 d4 e4 f4']],
    reference: [
      ['A2:A3', 'A3:A6'],
      ['a2 b3 c3 d3 e3 f3', 'a2 b3 c3 d3 e3 f3', 'a2 b4 c4 d4 e4 f4'],
    ],
  },
  {
    name: 'copy a row with a horizontal merge',
    fixture: merged('B2:D2'),
    edit: (s) => s.duplicateRow(2, 1, true),
    read: async (s) => [await merges(s), values(s).slice(1, 4)],
    expected: [['B2:D2'], ['a2 b2 b2 b2 e2 f2', 'a2 b2 b2 b2 e2 f2', 'a3 b3 c3 d3 e3 f3']],
  },
  {
    name: 'insert inside a filled column',
    fixture: filled,
    edit: (s) => s.insertRow(4, ['new']),
    read: formulas,
    expected: {
      H2: ['A2&B2', 'r2'],
      H3: ['A3&B3', 'r3'],
      H5: ['A5&B5', 'r4'],
      H6: ['A6&B6', 'r5'],
    },
  },
  {
    name: 'delete inside a filled column',
    fixture: filled,
    edit: (s) => s.spliceRows(3, 1),
    read: formulas,
    expected: { H2: ['A2&B2', 'r2'], H3: ['A3&B3', 'r4'], H4: ['A4&B4', 'r5'] },
  },
  {
    name: 'delete the first row of a filled column',
    fixture: filled,
    edit: (s) => s.spliceRows(2, 1),
    read: formulas,
    expected: { H2: ['A2&B2', 'r3'], H3: ['A3&B3', 'r4'], H4: ['A4&B4', 'r5'] },
    // The links still point to the deleted master.
    reference: { H2: ['error', 'r3'], H3: ['error', 'r4'], H4: ['error', 'r5'] },
  },
  {
    name: 'copy the first row of a filled column',
    fixture: filled,
    edit: (s) => s.duplicateRow(2, 1, true),
    read: formulas,
    expected: {
      H2: ['A2&B2', 'r2'],
      H3: ['A3&B3', 'r2'],
      H4: ['A4&B4', 'r3'],
      H5: ['A5&B5', 'r4'],
      H6: ['A6&B6', 'r5'],
    },
    // The copy is a second master with the text and range of the first one.
    reference: {
      H2: ['A2&B2', 'r2'],
      H3: ['A2&B2', 'r2'],
      H4: ['A4&B4', 'r3'],
      H5: ['A5&B5', 'r4'],
      H6: ['A6&B6', 'r5'],
    },
  },
  {
    name: 'insert inside a table',
    fixture: table,
    edit: (s) => s.insertRow(4, ['new', 9]),
    read: async (s) => [await tableRef(s), values(s)],
    expected: ['A2:B6', ['title', 'Key Units', 'x 1', 'new 9', 'y 2', 'z 3']],
    reference: ['A2:B5', ['title', 'Key Units', 'x 1', 'new 9', 'y 2', 'z 3']],
  },
  {
    name: 'insert after a table',
    fixture: table,
    edit: (s) => s.insertRow(6, ['new', 9]),
    read: async (s) => [await tableRef(s), values(s)],
    expected: ['A2:B5', ['title', 'Key Units', 'x 1', 'y 2', 'z 3', 'new 9']],
  },
  {
    name: 'delete inside a table',
    fixture: table,
    edit: (s) => s.spliceRows(4, 1),
    read: async (s) => [await tableRef(s), values(s)],
    expected: ['A2:B4', ['title', 'Key Units', 'x 1', 'z 3']],
    reference: ['A2:B5', ['title', 'Key Units', 'x 1', 'z 3']],
  },
  {
    name: 'use a row handle after an insertion',
    fixture: grid,
    edit(s) {
      const row = s.getRow(3);
      s.insertRow(1, ['new']);
      row.getCell(1).value = 'edited';
      row.commit();
    },
    read: values,
    expected: [
      'new',
      'a1 b1 c1 d1 e1 f1',
      'edited b2 c2 d2 e2 f2',
      'a3 b3 c3 d3 e3 f3',
      'a4 b4 c4 d4 e4 f4',
      'a5 b5 c5 d5 e5 f5',
      'a6 b6 c6 d6 e6 f6',
    ],
  },
];

async function run(Library, { fixture, edit, read }) {
  const sheet = new Library.Workbook().addWorksheet('Data');
  fixture(sheet);
  edit(sheet);
  return read(sheet);
}

let differences = 0;
for (const item of cases) {
  assert.deepEqual(await run(ExcelTS, item), item.expected, item.name + ': ExcelTS');
  const upstream = await run(ExcelJS, item);
  if (!('reference' in item)) {
    assert.deepEqual(upstream, item.expected, item.name + ': ExcelJS');
    continue;
  }
  differences++;
  assert.deepEqual(upstream, item.reference, item.name + ': ExcelJS difference');
}
console.log(`Verified ${cases.length} edits, ${differences} with a recorded ExcelJS difference`);
