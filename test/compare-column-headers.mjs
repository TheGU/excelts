#!/usr/bin/env node
// Compare live multi-line column headers with persisted worksheet cell text.
// Usage: node test/compare-column-headers.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

function snapshot(sheet, columnIndex) {
  const column = sheet.getColumn(columnIndex);
  const letter = String.fromCharCode(64 + columnIndex);
  return {
    metadata: {
      header: structuredClone(column.header),
      headers: structuredClone(column.headers),
      headerCount: column.headerCount,
    },
    cells: [1, 2, 3].map((row) => [
      `${letter}${row}`,
      sheet.findRow(row)?.findCell(columnIndex)?.value ?? null,
    ]),
  };
}

function exercise(Writer) {
  const book = new Writer.Workbook();
  const directSheet = book.addWorksheet('Direct');

  const directHeaders = ['Direct original', 'Direct second'];
  const direct = directSheet.getColumn(4);
  direct.header = directHeaders;
  const directIdentity = direct.header === directHeaders && direct.headers === directHeaders;
  directHeaders[0] = 'Direct edited input';
  directHeaders.push('Direct third');
  direct.headers[1] = 'Direct edited property';
  const directBeforeReassignment = snapshot(directSheet, 4);
  direct.header = ['Direct reassigned', 'Direct reassigned second'];

  const definedSheet = book.addWorksheet('Defined');
  const definitionHeaders = ['Defined original', 'Defined second'];
  definedSheet.columns = [
    { key: 'a' },
    { key: 'b' },
    { key: 'c' },
    { key: 'd' },
    { key: 'defined', header: definitionHeaders, width: 18 },
  ];
  const defined = definedSheet.getColumn('defined');
  const definitionIdentity =
    defined.header === definitionHeaders && defined.headers === definitionHeaders;
  definitionHeaders[0] = 'Defined edited input';
  definitionHeaders.push('Defined third');
  defined.headers[1] = 'Defined edited property';
  const definitionBeforeReassignment = snapshot(definedSheet, 5);
  defined.header = ['Defined reassigned', 'Defined reassigned second'];

  return {
    book,
    result: {
      identity: [directIdentity, definitionIdentity],
      beforeReassignment: [directBeforeReassignment, definitionBeforeReassignment],
      afterReassignment: [snapshot(directSheet, 4), snapshot(definedSheet, 5)],
    },
  };
}

const reference = exercise(ExcelJS);
assert.deepEqual(reference.result.identity, [true, true]);
for (const [i, prefix] of ['Direct', 'Defined'].entries()) {
  const { metadata, cells } = reference.result.beforeReassignment[i];
  assert.equal(metadata.headerCount, 3);
  assert.deepEqual(metadata.header, [
    prefix + ' edited input',
    prefix + ' edited property',
    prefix + ' third',
  ]);
  assert.deepEqual(metadata.headers, metadata.header);
  assert.deepEqual(
    cells.map(([, value]) => value),
    [prefix + ' original', prefix + ' second', null],
  );
}
assert.deepEqual(
  reference.result.afterReassignment.map(({ cells }) => cells),
  [
    [
      ['D1', 'Direct reassigned'],
      ['D2', 'Direct reassigned second'],
      ['D3', null],
    ],
    [
      ['E1', 'Defined reassigned'],
      ['E2', 'Defined reassigned second'],
      ['E3', null],
    ],
  ],
);
const referenceBytes = await reference.book.xlsx.writeBuffer();
const referenceReadback = await new ExcelJS.Workbook().xlsx.load(referenceBytes);
const referenceExpected = ['Direct', 'Defined'].map((name, index) =>
  snapshot(referenceReadback.getWorksheet(name), index === 0 ? 4 : 5),
);
const referenceSecondBytes = await referenceReadback.xlsx.writeBuffer();
const referenceSecondReadback = await new ExcelJS.Workbook().xlsx.load(referenceSecondBytes);
const referenceSecondExpected = ['Direct', 'Defined'].map((name, index) =>
  snapshot(referenceSecondReadback.getWorksheet(name), index === 0 ? 4 : 5),
);

for (const Writer of libraries) {
  const { book, result } = exercise(Writer);
  assert.deepEqual(
    result,
    reference.result,
    `${Writer === ExcelJS ? 'ExcelJS' : 'ExcelTS'} live headers and text`,
  );
  const bytes = await book.xlsx.writeBuffer();
  for (const Reader of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    assert.deepEqual(
      ['Direct', 'Defined'].map((name, index) =>
        snapshot(copy.getWorksheet(name), index === 0 ? 4 : 5),
      ),
      referenceExpected,
      `${Writer === ExcelJS ? 'ExcelJS' : 'ExcelTS'} writer to ${Reader === ExcelJS ? 'ExcelJS' : 'ExcelTS'} reader`,
    );
    const saved = await copy.xlsx.writeBuffer();
    for (const SecondReader of libraries) {
      const again = await new SecondReader.Workbook().xlsx.load(saved);
      assert.deepEqual(
        ['Direct', 'Defined'].map((name, index) =>
          snapshot(again.getWorksheet(name), index === 0 ? 4 : 5),
        ),
        referenceSecondExpected,
        'second save/read transfer',
      );
    }
  }
}

// Moving a definition must not silently overwrite edited worksheet text.
for (const Lib of libraries) {
  const book = new Lib.Workbook();
  const sheet = book.addWorksheet('Moved');
  const lines = ['first', 'second'];
  sheet.columns = [{ key: 'label', header: lines }];
  lines[0] = 'metadata';
  sheet.getCell('A1').value = 'manual';
  sheet.spliceColumns(1, 0, ['new']);
  assert.equal(sheet.getColumn(2).header, lines);
  assert.equal(sheet.getCell('B1').value, Lib === ExcelJS ? 'metadata' : 'manual');
}

console.log(
  `Verified multi-line column headers across ${libraries.length ** 2} transfers and ${libraries.length ** 3} second saves.`,
);
