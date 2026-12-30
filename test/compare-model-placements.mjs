// Compare shared image extents and hyperlinks across workbook model transfers.
// Usage: node test/compare-model-placements.mjs /tmp/excelts-reference [--reference]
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

function setup(Library, shareSize, shareLink) {
  const book = new Library.Workbook();
  const extent = { width: 20, height: 30 };
  const hyperlinks = { hyperlink: 'https://example.test/', tooltip: 'Start' };
  const sheets = ['One', 'Two'].map((name) => book.addWorksheet(name));
  const id = book.addImage({ buffer: png, extension: 'png' });
  for (const sheet of sheets) {
    sheet.addImage(id, {
      tl: { col: 0, row: 1 },
      ext: shareSize ? extent : structuredClone(extent),
      editAs: 'oneCell',
      hyperlinks: shareLink ? hyperlinks : structuredClone(hyperlinks),
    });
  }
  return book;
}

function records(book) {
  return book.worksheets.map((sheet) => {
    const image = sheet.getImages()[0];
    return {
      image,
      value: {
        ext: { width: image.range.ext.width, height: image.range.ext.height },
        hyperlinks: { ...image.range.hyperlinks },
        editAs: image.range.editAs,
      },
    };
  });
}

const initial = {
  ext: { width: 20, height: 30 },
  hyperlinks: { hyperlink: 'https://example.test/', tooltip: 'Start' },
  editAs: 'oneCell',
};
const edited = {
  ext: { width: 77, height: 30 },
  hyperlinks: { hyperlink: 'https://example.test/', tooltip: 'Edited' },
  editAs: 'oneCell',
};
let transfers = 0;
let reads = 0,
  pairs = 0;
for (const [name, Library] of libraries) {
  for (const [shareSize, shareLink] of [
    [true, true],
    [true, false],
    [false, true],
    [false, false],
  ]) {
    const source = setup(Library, shareSize, shareLink);
    const live = records(source);
    assert.equal(live[0].image.range.ext === live[1].image.range.ext, shareSize);
    assert.equal(live[0].image.range.hyperlinks === live[1].image.range.hyperlinks, shareLink);
    const copy = new Library.Workbook();
    copy.model = structuredClone(source.model);
    const restored = records(copy);
    assert.equal(restored[0].image.range.ext === restored[1].image.range.ext, shareSize);
    assert.equal(
      restored[0].image.range.hyperlinks === restored[1].image.range.hyperlinks,
      shareLink,
    );
    restored[0].image.range.ext.width = 77;
    restored[0].image.range.hyperlinks.tooltip = 'Edited';
    assert.deepEqual(
      records(source).map(({ value }) => value),
      [initial, initial],
      `${name}: source isolated`,
    );
    const expected = [
      edited,
      {
        ...initial,
        ext: shareSize ? edited.ext : initial.ext,
        hyperlinks: shareLink ? edited.hyperlinks : initial.hyperlinks,
      },
    ];
    assert.deepEqual(
      records(copy).map(({ value }) => value),
      expected,
      `${name}: model copy`,
    );
    const bytes = await copy.xlsx.writeBuffer();
    for (const [readerName, Reader] of libraries) {
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      assert.deepEqual(
        records(loaded).map(({ value }) => value),
        expected,
        `${name} -> ${readerName}`,
      );
      reads++;
      const secondBytes = await loaded.xlsx.writeBuffer();
      for (const [nextName, Next] of libraries) {
        const second = await new Next.Workbook().xlsx.load(secondBytes);
        assert.deepEqual(
          records(second).map(({ value }) => value),
          expected,
          `${name} -> ${readerName} -> ${nextName} second save`,
        );
        pairs++;
      }
    }
    transfers++;
  }
}
console.log(
  `Verified ${transfers} placement model transfers, ${reads} XLSX transfers and ${pairs} second saves.`,
);
