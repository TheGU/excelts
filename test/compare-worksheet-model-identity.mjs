// Compare worksheet identity and visibility during direct model replacement.
// Usage: node test/compare-worksheet-model-identity.mjs /tmp/excelts-reference [--reference]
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
const libraries = ExcelTS
  ? [
      ['ExcelJS', ExcelJS],
      ['ExcelTS', ExcelTS],
    ]
  : [['ExcelJS', ExcelJS]];

function makeSource(Library, changes) {
  const book = new Library.Workbook();
  book.addWorksheet('Cover').getCell('A1').value = 'cover';
  const sheet = book.addWorksheet('New', { state: 'hidden' });
  sheet.getCell('B2').value = 77;
  const model = structuredClone(book.model);
  const body = model.worksheets[1];
  for (const [key, value] of Object.entries(changes)) {
    if (value === undefined) delete body[key];
    else body[key] = value;
  }
  return model;
}

function makeDestination(Library, state) {
  const book = new Library.Workbook();
  const cover = book.addWorksheet('Cover');
  cover.getCell('A1').value = 'destination cover';
  const old = book.addWorksheet('Old');
  old.getCell('A1').value = 'old';
  old.state = state;
  return { book, cover, old };
}

function check(book, destination, { name = 'New', state = 'veryHidden', label }) {
  assert.deepEqual(
    book.worksheets.map((sheet) => [sheet.id, sheet.name, sheet.orderNo, sheet.state]),
    [
      [1, 'Cover', 1, 'visible'],
      [2, name, 2, state],
    ],
    label,
  );
  assert.equal(destination.cover.name, 'Cover', `${label}: cover handle`);
  assert.equal(destination.old.id, 2, `${label}: existing worksheet handle id`);
  assert.equal(destination.old.name, name, `${label}: existing worksheet handle name`);
  assert.equal(destination.old.getCell('B2').value, 77, `${label}: existing worksheet handle cell`);
  assert.equal(book.getWorksheet(name), destination.old, `${label}: lookup retains handle`);
}

const cases = [
  [
    'veryHidden destination wins over hidden source',
    'veryHidden',
    { state: 'hidden' },
    'New',
    'veryHidden',
  ],
  ['visible destination wins over hidden source', 'visible', { state: 'hidden' }, 'New', 'visible'],
  ['different incoming ID', 'veryHidden', { id: 9 }, 'New', 'veryHidden'],
  ['omitted incoming ID', 'veryHidden', { id: undefined }, 'New', 'veryHidden'],
  ['missing incoming name uses sheet2', 'veryHidden', { name: undefined }, 'sheet2', 'veryHidden'],
  ['missing incoming state', 'veryHidden', { state: undefined }, 'New', 'veryHidden'],
];

let replacements = 0;
let transfers = 0;
let wholeWorkbookTransfers = 0;
for (const [sourceName, Source] of libraries) {
  for (const [writerName, Writer] of libraries) {
    for (const [key, destinationState, incoming, expectedName, expectedState] of cases) {
      const label = `${sourceName} -> ${writerName} ${key}`;
      const destination = makeDestination(Writer, destinationState);
      const model = makeSource(Source, incoming);
      destination.book.getWorksheet('Old').model = model.worksheets[1];
      check(destination.book, destination, { name: expectedName, state: expectedState, label });
      const bytes = await destination.book.xlsx.writeBuffer();
      for (const [readerName, Reader] of libraries) {
        const loaded = await new Reader.Workbook().xlsx.load(bytes);
        assert.deepEqual(
          loaded.worksheets.map((sheet) => [
            sheet.id,
            sheet.name,
            sheet.orderNo,
            sheet.state,
            sheet.getCell('B2').value,
          ]),
          [
            [1, 'Cover', 0, 'visible', null],
            [2, expectedName, 1, expectedState, 77],
          ],
          `${label} -> ${readerName}`,
        );
        transfers++;
      }
      replacements++;
    }
  }
}

for (const [sourceName, Source] of libraries) {
  for (const [writerName, Writer] of libraries) {
    const label = `${sourceName} -> ${writerName} whole workbook`;
    const model = makeSource(Source, { state: 'hidden' });
    const book = new Writer.Workbook();
    book.model = model;
    assert.equal(book.getWorksheet('New').state, 'hidden', label);
    assert.equal(book.getWorksheet('New').getCell('B2').value, 77, label);
    const bytes = await book.xlsx.writeBuffer();
    for (const [readerName, Reader] of libraries) {
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      assert.equal(loaded.getWorksheet('New').state, 'hidden', `${label} -> ${readerName}`);
      wholeWorkbookTransfers++;
    }
  }
}
console.log(
  `Verified ${replacements} worksheet replacements, ${transfers} XLSX transfers and ${wholeWorkbookTransfers} whole-workbook transfers`,
);
