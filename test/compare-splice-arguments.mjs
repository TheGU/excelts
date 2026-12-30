// Compare public splice rest arguments with ExcelJS 4.4.0, including live and saved values.
// Usage: node test/compare-splice-arguments.mjs /tmp/excelts-reference [--reference]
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
const writers = ExcelTS
  ? [
      ['ExcelJS', ExcelJS],
      ['ExcelTS', ExcelTS],
    ]
  : [['ExcelJS', ExcelJS]];
const readers = writers;
const date = new Date('2020-01-02T03:04:05.000Z');
const formula = { formula: '7+1', result: 8 };

const cases = [
  [
    'JSON import across all three methods',
    (sheet) => {
      const data = JSON.parse(
        '{"cells":[7,null,{"formula":"1+1","result":2}],"rows":[[3,null,{"formula":"2+2","result":4}],[false,"tail"]],"columns":[[9,null,{"formula":"3+3","result":6}],["x",true]]}',
      );
      const row = sheet.addRow(['left', 'right']);
      assert.equal(row.splice(2, 0, ...data.cells), undefined);
      assert.equal(sheet.spliceRows(2, 0, ...data.rows), undefined);
      assert.equal(sheet.spliceColumns(5, 0, ...data.columns), undefined);
      assert.equal(sheet.getCell('G1').value, 'right');
      assert.equal(sheet.getCell('F2').value, true);
      assert.equal(sheet.getCell('E3').result, 6);
    },
  ],
  [
    'Column splice with falsy values and a new row',
    (sheet) => {
      sheet.addRows([['r1'], ['r2'], ['r3']]);
      sheet.spliceColumns(2, 0, [false, 0, '', 'tail']);
    },
    // ExcelJS blanks all three values and skips the new row. Check this
    // explicitly before expecting ExcelTS to retain the supplied data.
    (grid) => {
      assert.deepEqual(
        grid.slice(0, 4).map((row) => row[1]),
        [null, null, null, null],
      );
      [false, 0, '', 'tail'].forEach((value, i) => {
        grid[i][1] = value;
      });
    },
  ],
  [
    'Row.splice mixed tail',
    (sheet) => {
      const row = sheet.getRow(1);
      row.values = [undefined, 'left', 7, date, formula, 'right'];
      const tail = [undefined, 'inserted', date, formula, false, null];
      assert.equal(row.splice(2, 2, ...tail), undefined);
    },
  ],
  [
    'Row.splice empty tail',
    (sheet) => {
      const row = sheet.getRow(1);
      row.values = [undefined, 'left', 7, date, formula, 'right'];
      assert.equal(row.splice(2, 1), undefined);
    },
  ],
  [
    'Worksheet.spliceRows mixed tail',
    (sheet) => {
      sheet.getCell('A1').value = 'top';
      sheet.getCell('B2').value = 7;
      sheet.getCell('C2').value = date;
      sheet.getCell('D2').value = formula;
      sheet.getCell('A4').value = 'bottom';
      const tail = [
        [undefined, 'inserted', date],
        [undefined, formula],
      ];
      assert.equal(sheet.spliceRows(2, 1, ...tail), undefined);
    },
  ],
  [
    'Worksheet.spliceRows empty tail',
    (sheet) => {
      sheet.getCell('A1').value = 'top';
      sheet.getCell('B2').value = 7;
      sheet.getCell('C2').value = date;
      sheet.getCell('D2').value = formula;
      sheet.getCell('A4').value = 'bottom';
      assert.equal(sheet.spliceRows(2, 1), undefined);
    },
  ],
  [
    'Worksheet.spliceColumns mixed tail',
    (sheet) => {
      sheet.getCell('A1').value = 'left';
      sheet.getCell('B2').value = 7;
      sheet.getCell('C3').value = date;
      sheet.getCell('D4').value = formula;
      sheet.getCell('F1').value = 'right';
      const tail = [
        [undefined, 'inserted', date, formula],
        [undefined, 9],
      ];
      assert.equal(sheet.spliceColumns(2, 1, ...tail), undefined);
    },
  ],
  [
    'Worksheet.spliceColumns empty tail',
    (sheet) => {
      sheet.getCell('A1').value = 'left';
      sheet.getCell('B2').value = 7;
      sheet.getCell('C3').value = date;
      sheet.getCell('D4').value = formula;
      sheet.getCell('F1').value = 'right';
      assert.equal(sheet.spliceColumns(2, 1), undefined);
    },
  ],
];

function valueOf(cell) {
  const value = cell?.value ?? null;
  if (value instanceof Date) return { date: value.toISOString() };
  return value;
}

function snapshot(sheet) {
  return Array.from({ length: 6 }, (_, row) =>
    Array.from({ length: 10 }, (_, col) => valueOf(sheet.findRow(row + 1)?.findCell(col + 1))),
  );
}

async function run([writerName, Writer], [label, apply], expected) {
  const book = new Writer.Workbook();
  const sheet = book.addWorksheet('Arguments');
  apply(sheet);
  assert.deepEqual(snapshot(sheet), expected, `${label}: ${writerName} live values`);
  const bytes = await book.xlsx.writeBuffer();
  for (const [readerName, Reader] of readers) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    assert.deepEqual(
      snapshot(copy.getWorksheet('Arguments')),
      expected,
      `${label}: ${writerName} writer, ${readerName} first read`,
    );
    const second = await copy.xlsx.writeBuffer();
    for (const [nextName, Next] of readers) {
      const saved = await new Next.Workbook().xlsx.load(second);
      assert.deepEqual(
        snapshot(saved.getWorksheet('Arguments')),
        expected,
        `${label}: ${writerName} writer, ${readerName} reader, ${nextName} second read`,
      );
    }
  }
}

for (const testCase of cases) {
  const reference = new ExcelJS.Workbook();
  const referenceSheet = reference.addWorksheet('Arguments');
  testCase[1](referenceSheet);
  const expected = snapshot(referenceSheet);
  for (const writer of writers) {
    const grid = structuredClone(expected);
    if (writer[1] === ExcelTS) testCase[2]?.(grid);
    await run(writer, testCase, grid);
  }
}

console.log(
  `Verified ${cases.length} rest-argument splice cases across ${cases.length * writers.length ** 2} transfers and ${cases.length * writers.length ** 3} second reads`,
);
