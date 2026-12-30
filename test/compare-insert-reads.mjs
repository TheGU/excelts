// Compare reads of staged inserted rows during insertRows and spliceRows.
// Usage: node test/compare-insert-reads.mjs /tmp/excelts-reference [--reference]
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
  ...['getRow', 'findRow', 'getCell', 'findCell'].map((read) => ({ method: 'insertRows', read })),
  ...[0, 1, 2, 3].flatMap((count) =>
    ['getRow', 'findRow', 'getCell', 'findCell'].map((read) => ({
      method: 'spliceRows',
      count,
      read,
    })),
  ),
  ...['insertRows', 'spliceRows'].map((method) => ({
    method,
    read: 'getCell',
    sparse: true,
    count: 0,
  })),
  ...[2, 6, 9].map((start) => ({ method: 'insertRows', read: 'getCell', start })),
  { method: 'insertRows', read: 'getCell', sameRow: true },
];

function snapshot(sheet) {
  const rows = [];
  for (let n = 1; n <= sheet.rowCount; n++) {
    const row = sheet.findRow(n);
    rows.push(row ? [row.number, row.values] : null);
  }
  return { count: sheet.rowCount, rows };
}

function read(sheet, mode, n) {
  if (mode === 'getRow') return sheet.getRow(n).getCell(1);
  if (mode === 'findRow') return sheet.findRow(n)?.getCell(1);
  if (mode === 'getCell') return sheet.getCell('A' + n);
  return sheet.findCell(n, 1);
}

function apply(book, testCase) {
  const sheet = book.getWorksheet('InsertReads');
  sheet.columns = [{ header: 'Label', key: 'label' }, { key: 'copy' }];
  sheet.addRow({ label: 'top' });
  sheet.addRow({ label: 'bottom' });
  sheet.addRows([['fourth'], ['fifth']]);
  if (testCase.sparse) sheet.getRow(7).getCell(1).value = 'sparse-tail';
  const start = testCase.start ?? 2;
  let observed, held, previous;
  const later = testCase.sameRow ? { label: 'first' } : {};
  Object.defineProperty(later, testCase.sameRow ? 'copy' : 'label', {
    enumerable: true,
    get() {
      // ExcelJS evaluates keyed properties twice. Compare the first observation.
      if (held) return held.value + ' second';
      held = read(sheet, testCase.read, start);
      previous = sheet.findRow(start);
      observed = [
        held.value,
        sheet.rowCount,
        sheet.lastRow?.number,
        sheet.findCell(sheet.rowCount, 1)?.value,
      ];
      return held.value + ' second';
    },
  });
  const items = testCase.sameRow ? [later] : [{ label: 'first' }, later];
  if (testCase.start) items.push(['last']);
  let returned;
  if (testCase.method === 'insertRows') returned = sheet.insertRows(start, items);
  else sheet.spliceRows(start, testCase.count, ...items);
  const rows = Array.isArray(returned) ? returned : [];
  return {
    observed: [...observed, held === sheet.findCell(start, 1), previous === sheet.findRow(start)],
    handles: rows.map((row) => ({
      number: row.number,
      attached: sheet.findRow(row.number) === row,
    })),
    contents: snapshot(sheet),
  };
}

async function exercise([writerName, Writer], testCase, expected) {
  const book = new Writer.Workbook();
  book.addWorksheet('InsertReads');
  const result = apply(book, testCase);
  const label = `${testCase.method} count=${testCase.count ?? '-'} read=${testCase.read} sparse=${!!testCase.sparse}: ${writerName}`;
  // A shrinking splice leaves a trailing array hole in ExcelJS. Its
  // lastRow accessor sees that hole even though rowCount has contracted.
  const observed = [...expected.observed];
  if (testCase.count === 3) {
    assert.equal(observed[2], undefined);
    assert.equal(observed[1], 4);
    if (Writer === ExcelTS) observed[2] = 4;
  }
  assert.deepEqual(
    result,
    { observed, handles: expected.handles, contents: expected.contents },
    label,
  );
  const bytes = await book.xlsx.writeBuffer();
  for (const [readerName, Reader] of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    assert.deepEqual(
      snapshot(copy.getWorksheet('InsertReads')),
      expected.savedContents,
      `${label}, ${readerName} reader`,
    );
  }
}

for (const testCase of cases) {
  const book = new ExcelJS.Workbook();
  book.addWorksheet('InsertReads');
  const expected = apply(book, testCase);
  assert.equal(expected.observed[0], 'first');
  assert.deepEqual(expected.observed.slice(-2), [true, true]);
  const referenceBytes = await book.xlsx.writeBuffer();
  const referenceCopy = await new ExcelJS.Workbook().xlsx.load(referenceBytes);
  expected.savedContents = snapshot(referenceCopy.getWorksheet('InsertReads'));
  for (const library of libraries) await exercise(library, testCase, expected);
}
console.log(
  `Verified ${cases.length} inserted-row read cases across ${cases.length * libraries.length ** 2} XLSX transfers`,
);
