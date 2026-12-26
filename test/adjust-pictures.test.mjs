import test from 'node:test';
import assert from 'node:assert/strict';
import ExcelTS from '../lib/index.js';

const { Workbook } = ExcelTS;
const png =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';

function book() {
  const workbook = new Workbook();
  workbook.adjustReferences = true;
  const sheet = workbook.addWorksheet('Data');
  const id = workbook.addImage({ base64: png, extension: 'png' });
  return { workbook, sheet, add: (range) => sheet.addImage(id, range) };
}
const reload = async (workbook) => {
  const copy = new Workbook();
  await copy.xlsx.load(await workbook.xlsx.writeBuffer());
  return copy;
};
const corner = ({ nativeCol, nativeColOff, nativeRow, nativeRowOff }) =>
  [nativeCol, nativeColOff, nativeRow, nativeRowOff].join();
/** Each picture as its corners, or its first corner and size. */
const pictures = (sheet) =>
  sheet
    .getImages()
    .map(({ range: { tl, br, ext } }) => [corner(tl), br ? corner(br) : [ext.width, ext.height]]);
const box = (editAs, top, bottom) => ({
  tl: { nativeCol: 1, nativeColOff: 0, nativeRow: top, nativeRowOff: 100 },
  br: { nativeCol: 3, nativeColOff: 0, nativeRow: bottom, nativeRowOff: 100 },
  editAs,
});

test('a picture between two cells moves and resizes with both corners', async () => {
  const { workbook, sheet, add } = book();
  add(box('twoCell', 4, 9));
  sheet.insertRows(1, [[], []]);
  assert.deepEqual(pictures(sheet), [['1,0,6,100', '3,0,11,100']]);
  sheet.insertRow(9, []);
  assert.deepEqual(pictures(sheet), [['1,0,6,100', '3,0,12,100']]);
  sheet.insertRow(14, []);
  assert.deepEqual(pictures(sheet), [['1,0,6,100', '3,0,12,100']]);
  // The first corner goes to the row that takes its place, the last one as well.
  sheet.spliceRows(6, 2);
  assert.deepEqual(pictures(sheet), [['1,0,5,0', '3,0,10,100']]);
  sheet.spliceColumns(2, 1);
  assert.deepEqual(pictures(sheet), [['1,0,5,0', '2,0,10,100']]);
  sheet.spliceRows(3, 20);
  assert.deepEqual(pictures(sheet), [['1,0,2,0', '2,0,2,0']]);
  assert.deepEqual(pictures((await reload(workbook)).getWorksheet('Data')), pictures(sheet));
});

test('a picture on a range does not grow with lines before or after it', () => {
  const { sheet, add } = book();
  add({ tl: 'B5', br: 'C9', editAs: 'twoCell' });
  sheet.insertRow(10, []);
  sheet.insertRow(5, []);
  sheet.spliceColumns(4, 0, []);
  assert.deepEqual(pictures(sheet), [['1,0,5,0', '3,0,10,0']]);
  sheet.insertRow(10, []);
  assert.deepEqual(pictures(sheet), [['1,0,5,0', '3,0,11,0']]);
  sheet.spliceRows(11, 1);
  assert.deepEqual(pictures(sheet), [['1,0,5,0', '3,0,10,0']]);
});

test('a picture that moves with one cell keeps its size', () => {
  const { sheet, add } = book();
  // Rows of 15 points are 190500 EMU high.
  add(box('oneCell', 4, 9));
  add({ tl: { col: 5, row: 4 }, ext: { width: 50, height: 90 } });
  sheet.getRow(1).height = 40;
  sheet.insertRow(3, []);
  assert.deepEqual(pictures(sheet), [
    ['1,0,5,100', '3,0,10,100'],
    ['5,0,5,0', [50, 90]],
  ]);
  sheet.insertRow(8, []);
  assert.deepEqual(pictures(sheet)[0], ['1,0,5,100', '3,0,10,100']);
  // Six rows of 15 points reach as far as four of them and a row of 30 points.
  sheet.getRow(8).height = 30;
  sheet.spliceRows(8, 1);
  assert.deepEqual(pictures(sheet)[0], ['1,0,5,100', '3,0,11,100']);
  // Its rows are gone, but the picture is not.
  sheet.spliceRows(4, 8);
  assert.deepEqual(pictures(sheet), [
    ['1,0,3,0', '3,0,9,0'],
    ['5,0,3,0', [50, 90]],
  ]);
});

test('an absolute picture stays in its place on the sheet', () => {
  const { sheet, add } = book();
  sheet.getRow(1).height = 30;
  add(box('absolute', 4, 9));
  add({
    tl: { nativeCol: 5, nativeColOff: 0, nativeRow: 4, nativeRowOff: 100 },
    ext: { width: 50, height: 90 },
    editAs: 'absolute',
  });
  // The first row is as high as two others.
  sheet.spliceRows(1, 1);
  assert.deepEqual(pictures(sheet), [
    ['1,0,5,100', '3,0,10,100'],
    ['5,0,5,100', [50, 90]],
  ]);
  sheet.insertRow(2, []);
  sheet.spliceColumns(1, 0, [], []);
  assert.deepEqual(pictures(sheet), [
    ['1,0,5,100', '3,0,10,100'],
    ['5,0,5,100', [50, 90]],
  ]);
});

test('a sized picture between two cells grows by the inserted rows', () => {
  const { sheet, add } = book();
  const ext = Object.freeze({ width: 50, height: 90 });
  add({ tl: { col: 1, row: 4 }, ext, editAs: 'twoCell' });
  const [picture] = sheet.getImages();
  picture.range.altText = 'Logo';
  sheet.insertRow(6, []);
  assert.deepEqual(pictures(sheet), [['1,0,4,0', [50, 110]]]);
  assert.equal(sheet.getImages()[0], picture);
  assert.equal(picture.range.altText, 'Logo');
  assert.equal(ext.height, 90);
  sheet.spliceRows(5, 2);
  assert.deepEqual(pictures(sheet), [['1,0,4,0', [50, 70]]]);
});

test('without the setting pictures and note boxes stay', () => {
  const { workbook, sheet, add } = book();
  workbook.adjustReferences = false;
  add(box('twoCell', 4, 9));
  sheet.getCell('A5').note = {
    texts: [{ text: 'x' }],
    anchor: '1, 0, 4, 0, 3, 0, 9, 0',
    editAs: 'twoCells',
  };
  sheet.insertRow(1, []);
  assert.deepEqual(pictures(sheet), [['1,0,4,100', '3,0,9,100']]);
  assert.equal(sheet.getCell('A6').note.anchor, '1, 0, 4, 0, 3, 0, 9, 0');
});

test('explicit note boxes follow their mode', async () => {
  const { workbook, sheet } = book();
  const note = (editAs) => ({
    texts: [{ text: 'x' }],
    anchor: '1, 5, 4, 2, 3, 5, 9, 2',
    ...(editAs && { editAs }),
  });
  const shared = note('twoCells');
  sheet.getCell('A5').note = shared;
  sheet.getCell('B5').note = shared;
  sheet.getCell('C5').note = note('oneCells');
  sheet.getCell('D5').note = note();
  sheet.getCell('E5').note = 'plain';
  sheet.getCell('F5').note = { texts: [{ text: 'y' }] };
  sheet.insertRow(1, []);
  sheet.insertRow(8, []);
  const anchors = (from) =>
    ['A', 'B', 'C', 'D', 'F'].map((col) => from.getCell(col + 6).note.anchor);
  const expected = [
    '1, 5, 5, 2, 3, 5, 11, 2',
    '1, 5, 5, 2, 3, 5, 11, 2',
    '1, 5, 5, 2, 3, 5, 10, 2',
    // By default a note box neither moves nor resizes.
    '1, 5, 4, 2, 3, 5, 9, 2',
    undefined,
  ];
  assert.deepEqual(anchors(sheet), expected);
  assert.equal(shared.anchor, '1, 5, 4, 2, 3, 5, 9, 2');
  assert.equal(sheet.getCell('E6').note, 'plain');
  assert.deepEqual(
    anchors((await reload(workbook)).getWorksheet('Data')).slice(0, 4),
    expected.slice(0, 4),
  );
  // A box without any row left would be invalid. The note gets its usual box.
  sheet.getCell('A1').note = { ...shared, anchor: '1, 5, 20, 2, 3, 5, 22, 2' };
  sheet.spliceRows(20, 5);
  assert.equal('anchor' in sheet.getCell('A1').note, false);
  assert.equal(sheet.getCell('A1').note.editAs, 'twoCells');
  await workbook.xlsx.writeBuffer();
});

test('a picture at the end of the sheet stays on it', () => {
  const { sheet, add } = book();
  add({ tl: { col: 0, row: 1048570 }, br: { col: 2, row: 1048576 }, editAs: 'twoCell' });
  add({ tl: { col: 0, row: 1048570 }, br: { col: 2, row: 1048576 }, editAs: 'oneCell' });
  add({ tl: { col: 0, row: 1048570 }, br: { col: 2, row: 1048576 }, editAs: 'absolute' });
  sheet.insertRows(5, [[], [], []]);
  assert.deepEqual(
    pictures(sheet).map(([start]) => start),
    ['0,0,1048573,0', '0,0,1048573,0', '0,0,1048570,0'],
  );
  // The last row takes a corner that would leave the sheet.
  sheet.insertRows(5, [[], [], [], [], []]);
  assert.deepEqual(
    pictures(sheet).map(([start]) => start),
    ['0,0,1048575,0', '0,0,1048575,0', '0,0,1048570,0'],
  );
});
