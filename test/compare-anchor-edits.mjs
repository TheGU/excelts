import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { png } from './image-examples.mjs';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [['ExcelJS', ExcelJS]];
if (!referenceOnly) libraries.push(['ExcelTS', (await import('@thegu/excelts')).default]);

function addPicture(book) {
  const sheet = book.addWorksheet('Anchors');
  sheet.getColumn(2).width = 20;
  sheet.getRow(3).height = 32;
  const imageId = book.addImage({ buffer: png, extension: 'png' });
  sheet.addImage(imageId, {
    tl: { col: 1, row: 2 },
    br: { col: 5, row: 8 },
  });
  return sheet;
}

// Known difference: offsets for a width of 20 and a height of 32 are width *
// 10000 in ExcelJS and EMU in ExcelTS.
const scales = new Map([
  ['ExcelJS', [200000, 320000]],
  ['ExcelTS', [1333500, 406400]],
]);

function editAnchor(image, edit, library) {
  const [width, height] = scales.get(library);
  if (edit === 'fractional') {
    image.range.tl.col = 1.5;
    image.range.tl.row = 2.25;
    assert.equal(image.range.tl.nativeColOff, width / 2);
    assert.equal(image.range.tl.nativeRowOff, height / 4);
    image.range.tl.nativeColOff = 75000;
    image.range.tl.nativeRowOff = 80000;
  } else if (edit === 'native') {
    image.range.tl.nativeCol = 2;
    image.range.tl.nativeRow = 3;
    image.range.tl.nativeColOff = 12345;
    image.range.tl.nativeRowOff = 23456;
  } else {
    image.range.tl.model = { nativeCol: 2, nativeRow: 3, nativeColOff: 1000, nativeRowOff: 2000 };
    image.range.br.model = { nativeCol: 6, nativeRow: 9, nativeColOff: 3000, nativeRowOff: 4000 };
  }
}

function coordinates(image) {
  const { tl, br } = image.range;
  return {
    tl: [tl.nativeCol, tl.nativeRow, tl.nativeColOff, tl.nativeRowOff],
    br: [br.nativeCol, br.nativeRow, br.nativeColOff, br.nativeRowOff],
  };
}

const edits = {
  fractional: { tl: [1, 2, 75000, 80000], br: [5, 8, 0, 0] },
  native: { tl: [2, 3, 12345, 23456], br: [5, 8, 0, 0] },
  'replace-model': { tl: [2, 3, 1000, 2000], br: [6, 9, 3000, 4000] },
};
let transfers = 0;
for (const [writerName, Writer] of libraries)
  for (const [edit, expected] of Object.entries(edits)) {
    const book = new Writer.Workbook();
    const sheet = addPicture(book);
    const image = sheet.getImages()[0];
    editAnchor(image, edit, writerName);
    assert.deepEqual(coordinates(image), expected);
    const bytes = await book.xlsx.writeBuffer();
    for (const [readerName, Reader] of libraries) {
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      const out = loaded.getWorksheet('Anchors').getImages()[0];
      assert.deepEqual(coordinates(out), expected, `${writerName} ${edit} -> ${readerName}`);
      if (edit === 'fractional') {
        const [width, height] = scales.get(readerName);
        assert.deepEqual(
          [out.range.tl.col, out.range.tl.row],
          [1 + 75000 / width, 2 + 80000 / height],
        );
      }
      const independent = await new Reader.Workbook().xlsx.load(bytes);
      out.range.tl.nativeRowOff = 6400;
      assert.deepEqual(coordinates(independent.getWorksheet().getImages()[0]), expected);
      const edited = await loaded.xlsx.writeBuffer();
      for (const [, FinalReader] of libraries) {
        const copy = await new FinalReader.Workbook().xlsx.load(edited);
        assert.deepEqual(coordinates(copy.getWorksheet().getImages()[0]), {
          tl: [...expected.tl.slice(0, 3), 6400],
          br: expected.br,
        });
        transfers++;
      }
    }
  }
console.log(`Verified ${transfers} image anchor write, edit and reload transfers`);
