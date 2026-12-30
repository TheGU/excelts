// Compare direct worksheet model inputs, including registered image placements.
// Usage: node test/compare-worksheet-model-inputs.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { png } from './image-examples.mjs';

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

function sourceModel(Library) {
  const book = new Library.Workbook();
  const sheet = book.addWorksheet('Input');
  sheet.getCell('B2').value = 12;
  sheet.autoFilter = 'A1:B7';
  const imageId = book.addImage({ buffer: png, extension: 'png' });
  sheet.addImage(imageId, 'D2:E4');
  return structuredClone(sheet.model);
}

function destination(Library, name = 'Input') {
  const book = new Library.Workbook();
  const sheet = book.addWorksheet(name);
  sheet.getCell('A1').value = 'old';
  sheet.getCell('A2').value = 'old row';
  return { book, sheet };
}

function check(sheet, label) {
  assert.equal(sheet.getCell('B2').value, 12, `${label}: value`);
  assert.equal(sheet.autoFilter, 'A1:B7', `${label}: filter`);
  assert.equal(sheet.getImages().length, 1, label);
  const [picture] = sheet.getImages();
  assert.ok(picture, `${label}: picture exists`);
  assert.equal(picture.model.imageId, 0, `${label}: registered image`);
  assert.deepEqual(
    picture.range.tl.model,
    {
      nativeCol: 3,
      nativeRow: 1,
      nativeColOff: 0,
      nativeRowOff: 0,
    },
    `${label}: picture top-left`,
  );
  assert.deepEqual(
    picture.range.br.model,
    {
      nativeCol: 5,
      nativeRow: 4,
      nativeColOff: 0,
      nativeRowOff: 0,
    },
    `${label}: picture bottom-right`,
  );
}

let replacements = 0;
let transfers = 0;
for (const [sourceName, Source] of libraries) {
  const model = sourceModel(Source);
  for (const [writerName, Writer] of libraries) {
    const { book, sheet } = destination(Writer);
    // Image registrations belong to the destination workbook and must exist before assignment.
    book.addImage({ buffer: png, extension: 'png' });
    sheet.model = structuredClone(model);
    const label = `${sourceName} -> ${writerName}`;
    check(sheet, label);
    const bytes = await book.xlsx.writeBuffer();
    for (const [readerName, Reader] of libraries) {
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      check(loaded.getWorksheet('Input'), `${label} -> ${readerName}`);
      transfers++;
    }
    replacements++;
  }
}

// Declaration projection intentionally omits runtime-only row records.
const projectedFrom = sourceModel(ExcelJS);
const projection = Object.fromEntries(
  [
    'id',
    'name',
    'properties',
    'pageSetup',
    'headerFooter',
    'rowBreaks',
    'views',
    'autoFilter',
    'media',
    'merges',
  ]
    .map((key) => [key, key === 'media' ? [] : projectedFrom[key]])
    .filter(([key, value]) => key === 'media' || value !== undefined),
);
const upstream = destination(ExcelJS);
assert.throws(() => {
  upstream.sheet.model = structuredClone(projection);
});
if (ExcelTS) {
  const target = destination(ExcelTS);
  target.sheet.model = structuredClone(projection);
  assert.equal(target.sheet.getCell('A1').value, null, 'projection clears old rows');
  assert.equal(target.sheet.getCell('A2').value, null, 'projection clears later old rows');
  assert.equal(target.sheet.autoFilter, 'A1:B7', 'projection retains filter');

  const bytes = await target.book.xlsx.writeBuffer();
  for (const [readerName, Reader] of libraries) {
    const copy = (await new Reader.Workbook().xlsx.load(bytes)).getWorksheet('Input');
    assert.equal(copy.getCell('A2').value, null, readerName);
    assert.equal(copy.autoFilter, 'A1:B7', readerName);
    assert.equal(copy.getImages().length, 0, readerName);
    transfers++;
  }

  // Invalid placements must fail before the existing worksheet is changed.
  for (const [label, media] of [
    [
      'raw media without placement',
      [{ type: 'image', name: 'image1', extension: 'png', buffer: png }],
    ],
    [
      'missing image registration',
      [
        {
          type: 'image',
          imageId: 9,
          range: { tl: { nativeCol: 3, nativeRow: 1 }, br: { nativeCol: 5, nativeRow: 3 } },
        },
      ],
    ],
  ]) {
    const { sheet } = destination(ExcelTS, 'Keep');
    sheet.autoFilter = 'A1:B7';
    const prior = structuredClone(sheet.model);
    const old = sheet.getCell('A1');
    assert.throws(
      () => {
        sheet.model = { ...sourceModel(ExcelJS), media };
      },
      undefined,
      label,
    );
    assert.equal(sheet.getCell('A1'), old, label);
    assert.deepEqual(sheet.model, prior, label);
    assert.equal(sheet.getCell('A1').value, 'old', `${label}: old cell retained`);
    assert.equal(sheet.getCell('A2').value, 'old row', `${label}: old second row retained`);
    assert.equal(sheet.autoFilter, 'A1:B7', `${label}: old filter retained`);
    assert.equal(sheet.getImages().length, 0, `${label}: no partial image`);
  }
}

console.log(
  `Verified ${replacements} direct worksheet replacements and ${transfers} XLSX transfers`,
);
