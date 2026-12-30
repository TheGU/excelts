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

function makeScale(Library) {
  const book = new Library.Workbook();
  const worksheet = book.addWorksheet('Scale');
  worksheet.getColumn(2).width = 20;
  worksheet.getRow(3).height = 32;
  return worksheet;
}

function addPicture(book) {
  const original = book.addWorksheet('Original');
  const assigned = book.addWorksheet('Assigned');
  assigned.getColumn(2).width = 20;
  assigned.getRow(3).height = 32;
  const imageId = book.addImage({ buffer: png, extension: 'png' });
  original.addImage(imageId, {
    tl: { col: 1.125, row: 2.25 },
    br: { col: 5, row: 8 },
  });
  return { original, assigned, image: original.getImages()[0] };
}

function state(image) {
  const anchor = image.range.tl;
  return {
    native: [anchor.nativeCol, anchor.nativeRow, anchor.nativeColOff, anchor.nativeRowOff],
    displayed: [anchor.col, anchor.row],
  };
}

// Known difference: ExcelJS offsets are width * 10000 and a default cell is
// 640000 by 180000. ExcelTS offsets are EMU, 609600 by 190500.
const units = {
  ExcelJS: { cell: [640000, 180000], wide: [200000, 320000], first: [80000, 45000] },
  ExcelTS: { cell: [609600, 190500], wide: [1333500, 406400], first: [76200, 47625] },
};
function shown([col, row, colOff, rowOff], [width, height]) {
  return {
    native: [col, row, colOff, rowOff],
    displayed: [
      col + Math.min(width - 1, colOff) / width,
      row + Math.min(height - 1, rowOff) / height,
    ],
  };
}
function states(library) {
  const { cell, wide, first } = units[library];
  const point = [1, 2, ...first];
  const edited = [1, 2, wide[0] / 2, wide[1] / 2];
  return {
    before: shown(point, cell),
    afterAssign: shown(point, wide),
    afterEdit: shown(edited, wide),
    afterClear: shown(edited, cell),
  };
}

let xlsxTransfers = 0;
let mixedTransfers = 0;
for (const [writerName, Writer] of libraries) {
  const { before, afterAssign, afterEdit, afterClear } = states(writerName);
  const book = new Writer.Workbook();
  const { original, assigned, image } = addPicture(book);
  assert.deepEqual(state(image), before, `${writerName} before assignment`);
  image.range.tl.worksheet = assigned;
  assert.deepEqual(state(image), afterAssign, `${writerName} after assignment`);
  assert.equal(original.getImages()[0], image, `${writerName} placement stays on original`);
  image.range.tl.col = 1.5;
  image.range.tl.row = 2.5;
  assert.deepEqual(state(image), afterEdit, `${writerName} edited with assigned scale`);
  image.range.tl.worksheet = undefined;
  assert.deepEqual(state(image), afterClear, `${writerName} after clearing worksheet`);
  assert.equal(
    original.getImages()[0],
    image,
    `${writerName} placement stays on original after clear`,
  );

  for (const scale of [undefined, assigned]) {
    image.range.tl.worksheet = scale;
    assert.deepEqual(state(image), scale ? afterEdit : afterClear);
    const bytes = await book.xlsx.writeBuffer();
    for (const [readerName, Reader] of libraries) {
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      const loadedOriginal = loaded.getWorksheet('Original');
      const loadedAssigned = loaded.getWorksheet('Assigned');
      const loadedImage = loadedOriginal.getImages()[0];
      assert.ok(loadedImage, `${writerName} -> ${readerName} image on original sheet`);
      assert.equal(
        loadedAssigned.getImages().length,
        0,
        `${writerName} -> ${readerName} no image moved`,
      );
      assert.deepEqual(
        state(loadedImage),
        shown(afterEdit.native, units[readerName].cell),
        `${writerName} -> ${readerName} roundtrip anchor`,
      );
      assert.equal(loadedImage.range.tl.worksheet, loadedOriginal);
      xlsxTransfers++;
    }
  }

  for (const [scaleName, ScaleLibrary] of libraries) {
    if (Writer !== ExcelJS) {
      const blank = new ScaleLibrary.Workbook().addWorksheet('Blank');
      const count = blank.columns?.length;
      const point = new Writer.Anchor(blank, { col: 1.125, row: 2.25 });
      assert.deepEqual([point.col, point.row], before.displayed);
      assert.equal(blank.columns?.length, count);
      assert.equal(blank.rowCount, 0);
    }
    const externalScale = makeScale(ScaleLibrary);
    const mixedBook = new Writer.Workbook();
    const { original: mixedOriginal, image: mixedImage } = addPicture(mixedBook);
    mixedImage.range.tl.worksheet = externalScale;
    assert.equal(
      mixedImage.range.tl.worksheet,
      externalScale,
      `${writerName} assigned ${scaleName} worksheet identity`,
    );
    assert.ok(
      Object.keys(mixedImage.range.tl).includes('worksheet'),
      `${writerName} assigned worksheet remains enumerable`,
    );
    assert.deepEqual(state(mixedImage), afterAssign);
    assert.equal(mixedOriginal.getImages()[0], mixedImage);
    mixedImage.range.tl.col = 1.5;
    mixedImage.range.tl.row = 2.5;
    assert.deepEqual(state(mixedImage), afterEdit);
    assert.equal(mixedImage.range.tl.worksheet, externalScale);
    externalScale.getColumn(2).width = 40;
    externalScale.getRow(3).height = 64;
    assert.deepEqual(
      state(mixedImage),
      { native: afterEdit.native, displayed: [1.25, 2.25] },
      `${writerName} live dimension edits from ${scaleName}`,
    );
    externalScale.getColumn(2).width = 20;
    externalScale.getRow(3).height = 32;
    assert.deepEqual(state(mixedImage), afterEdit);

    for (const retained of [true, false]) {
      if (!retained) {
        mixedImage.range.tl.worksheet = undefined;
        assert.equal(mixedImage.range.tl.worksheet, undefined);
        assert.deepEqual(state(mixedImage), afterClear);
      }
      const mixedBytes = await mixedBook.xlsx.writeBuffer();
      for (const [readerName, Reader] of libraries) {
        const loaded = await new Reader.Workbook().xlsx.load(mixedBytes);
        const loadedOriginal = loaded.getWorksheet('Original');
        const loadedImage = loadedOriginal.getImages()[0];
        assert.ok(
          loadedImage,
          `${writerName} scaled by ${scaleName} (${retained ? 'retained' : 'cleared'}) -> ${readerName} image`,
        );
        assert.deepEqual(
          state(loadedImage),
          shown(afterEdit.native, units[readerName].cell),
          `${writerName} scaled by ${scaleName} (${retained ? 'retained' : 'cleared'}) -> ${readerName} offsets`,
        );
        assert.equal(loadedImage.range.tl.worksheet, loadedOriginal);
        mixedTransfers++;
      }
    }
  }
}
console.log(
  `Verified ${libraries.length ** 2} XLSX writer and reader pairs (${xlsxTransfers} same-workbook transfers and ${mixedTransfers} external-scale transfers across ${libraries.length ** 3} writer, scale, and reader combinations)`,
);
