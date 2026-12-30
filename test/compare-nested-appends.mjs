// Compare appends triggered while worksheet input rows are being read.
// Usage: node test/compare-nested-appends.mjs /tmp/excelts-reference [--reference]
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

const cases = [
  { kind: 'object', action: 'append' },
  { kind: 'array', action: 'append' },
  { kind: 'object', action: 'distant' },
  { kind: 'array', action: 'distant' },
  { kind: 'object', action: 'replace' },
  { kind: 'object', action: 'multi' },
  { kind: 'object', action: 'batch' },
  { kind: 'array', action: 'batch' },
];

function snapshot(sheet) {
  const rows = [];
  for (let n = 1; n <= sheet.rowCount; n++) {
    const row = sheet.findRow(n);
    rows.push(row ? [row.number, row.values] : null);
  }
  return { count: sheet.rowCount, rows };
}

function apply(book, testCase) {
  const sheet = book.getWorksheet('Append');
  sheet.columns = [{ header: 'Value', key: 'value' }];
  let invoked = false;
  let inner;
  const getter = () => {
    if (!invoked) {
      invoked = true;
      if (testCase.action === 'append' || testCase.action === 'batch')
        inner = sheet.addRow(['inner']);
      if (testCase.action === 'distant') {
        inner = sheet.getRow(5);
        inner.getCell(1).value = 'distant';
      }
      if (testCase.action === 'replace') {
        const replacementBook = new book.constructor();
        const replacement = replacementBook.addWorksheet('Append');
        replacement.addRow(['replacement']);
        sheet.model = replacement.model;
      }
      if (testCase.action === 'multi') inner = sheet.addRows([['inner-1'], ['inner-2']]);
    }
    return 'outer';
  };
  const object = {};
  Object.defineProperty(object, 'value', { enumerable: true, get: getter });
  const values = [];
  Object.defineProperty(values, '0', { enumerable: true, get: getter });
  values.length = 1;
  const input = testCase.kind === 'object' ? object : values;
  const outer =
    testCase.action === 'batch'
      ? sheet.addRows([['before'], input, ['after']])[1]
      : sheet.addRow(input);
  const live = {
    outer: outer.number,
    inner: Array.isArray(inner) ? inner.map((row) => row.number) : (inner?.number ?? null),
    attached: sheet.findRow(outer.number) === outer,
  };
  return { live, contents: snapshot(sheet) };
}

async function run([writerName, Writer], testCase, expected) {
  const book = new Writer.Workbook();
  book.addWorksheet('Append');
  const result = apply(book, testCase);
  const label = `${testCase.kind} ${testCase.action}: ${writerName}`;
  assert.deepEqual(result.live, expected.live, label);
  assert.deepEqual(result.contents, expected.contents, `${label}, live contents`);
  const bytes = await book.xlsx.writeBuffer();
  for (const [readerName, Reader] of readers) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    assert.deepEqual(
      snapshot(copy.getWorksheet('Append')),
      expected.savedContents,
      `${label}, ${readerName} reader`,
    );
  }
}

for (const testCase of cases) {
  const book = new ExcelJS.Workbook();
  book.addWorksheet('Append');
  const expected = apply(book, testCase);
  const referenceBytes = await book.xlsx.writeBuffer();
  const referenceCopy = await new ExcelJS.Workbook().xlsx.load(referenceBytes);
  expected.savedContents = snapshot(referenceCopy.getWorksheet('Append'));
  for (const writer of writers) await run(writer, testCase, expected);
}
console.log(
  `Verified ${cases.length} nested append cases across ${cases.length * writers.length ** 2} XLSX transfers`,
);
