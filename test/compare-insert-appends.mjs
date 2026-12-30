// Compare appends triggered while insert and splice inputs are read.
// Usage: node test/compare-insert-appends.mjs /tmp/excelts-reference [--reference]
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
const libraries = [['ExcelJS', ExcelJS]];
if (ExcelTS) libraries.push(['ExcelTS', ExcelTS]);

const cases = [
  { method: 'insertRow', sparse: false },
  { method: 'insertRow', sparse: true },
  { method: 'insertRows', sparse: false },
  { method: 'insertRows', sparse: true },
  { method: 'spliceRows', count: 0, sparse: false },
  { method: 'spliceRows', count: 0, sparse: true },
  { method: 'spliceRows', count: 1, sparse: false },
  { method: 'spliceRows', count: 2, sparse: false, survivor: true },
  { method: 'spliceRows', count: 2, sparse: true },
  { method: 'spliceRows', count: 2, sparse: false, deleteTail: true },
  { method: 'insertRow', sparse: false, distant: true },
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
  const sheet = book.getWorksheet('InsertAppend');
  sheet.columns = [{ header: 'Label', key: 'label' }];
  sheet.addRow({ label: 'top' });
  sheet.addRow({ label: 'bottom' });
  if (testCase.sparse) sheet.getRow(5).getCell(1).value = 'sparse-tail';
  if (testCase.survivor) sheet.addRow(['survivor']);
  let invoked = false;
  let inner;
  const object = {};
  Object.defineProperty(object, 'label', {
    enumerable: true,
    get() {
      if (!invoked) {
        invoked = true;
        if (testCase.distant) sheet.getCell('A10').value = 'far';
        inner = sheet.addRow({ label: 'inner' });
      }
      return 'outer';
    },
  });

  let returned;
  if (testCase.method === 'insertRow') returned = sheet.insertRow(2, object);
  else if (testCase.method === 'insertRows')
    returned = sheet.insertRows(2, [object, { label: 'second' }]);
  else sheet.spliceRows(2, testCase.count, object);
  const returnedRows = Array.isArray(returned) ? returned : returned ? [returned] : [];
  return {
    identity: {
      innerIsAttached: inner ? sheet.findRow(inner.number) === inner : false,
      returnedAreAttached: returnedRows.map((row) => sheet.findRow(row.number) === row),
      returnedNumbers: returnedRows.map((row) => row.number),
    },
    innerNumber: inner?.number ?? null,
    contents: snapshot(sheet),
  };
}

async function exercise([writerName, Writer], testCase, expected) {
  const book = new Writer.Workbook();
  book.addWorksheet('InsertAppend');
  const result = apply(book, testCase);
  // ExcelJS leaves the final deleted row in place when the cut reaches
  // the end. ExcelTS drops it and uses the first free row for the append.
  if (testCase.deleteTail && Writer === ExcelTS) {
    assert.deepEqual(expected.contents.rows[2], [3, [, 'bottom']]);
    const contents = {
      count: 3,
      rows: [
        [1, [, 'Label']],
        [2, [, 'outer']],
        [3, [, 'inner']],
      ],
    };
    expected = { ...expected, innerNumber: 3, contents, savedContents: contents };
  }
  const label = `${testCase.method} count=${testCase.count ?? '-'} sparse=${testCase.sparse}: ${writerName}`;
  assert.deepEqual(result.identity, expected.identity, `${label}, handles`);
  assert.equal(result.innerNumber, expected.innerNumber, `${label}, nested append position`);
  assert.deepEqual(result.contents, expected.contents, `${label}, live contents`);
  const bytes = await book.xlsx.writeBuffer();
  for (const [readerName, Reader] of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    assert.deepEqual(
      snapshot(copy.getWorksheet('InsertAppend')),
      expected.savedContents,
      `${label}, ${readerName} reader`,
    );
  }
}

for (const testCase of cases) {
  const book = new ExcelJS.Workbook();
  book.addWorksheet('InsertAppend');
  const expected = apply(book, testCase);
  const bytes = await book.xlsx.writeBuffer();
  const copy = await new ExcelJS.Workbook().xlsx.load(bytes);
  expected.savedContents = snapshot(copy.getWorksheet('InsertAppend'));
  for (const library of libraries) await exercise(library, testCase, expected);
}
console.log(
  `Verified ${cases.length} input append cases across ${cases.length * libraries.length ** 2} XLSX transfers`,
);
