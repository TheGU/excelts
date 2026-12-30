import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook, ValueType, stream } from '@thegu/excelts';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

const link = { text: '', hyperlink: 'https://example.test/blank', tooltip: 'No label' };
const path = 'xl/worksheets/sheet1.xml';
async function linkedInput() {
  const source = new Workbook();
  const cell = source.addWorksheet('Data').getCell('A1');
  cell.value = { ...link, text: 'Before' };
  cell.numFmt = '0.00';
  const files = unzipSync(await source.xlsx.writeBuffer());
  const original = strFromU8(files[path]);
  return (replacement) => {
    files[path] = strToU8(original.replace(/<c r="A1"[\s\S]*?<\/c>/, replacement));
    return zipSync(files);
  };
}
function check(cell) {
  assert.equal(cell.type, ValueType.Hyperlink);
  assert.deepEqual(cell.value, link);
  assert.equal(cell.text, '');
  assert.equal(cell.html, '');
  assert.equal(cell.toCsvString(), link.hyperlink);
}

test('explicit blanks retain their link, tooltip and style through model and XLSX saves', async () => {
  const input = await linkedInput();
  for (const raw of [
    '<c r="A1" s="1"/>',
    '<c r="A1" s="1" t="inlineStr"><is/></c>',
    '<c r="A1" s="1" t="str"><v/></c>',
  ]) {
    const book = await new Workbook().xlsx.load(input(raw), {
      limits: { maxRows: 1, maxCells: 1 },
    });
    check(book.getWorksheet().getCell('A1'));
    const modelCopy = new Workbook();
    modelCopy.model = book.model;
    check(modelCopy.getWorksheet().getCell('A1'));
    for (const useSharedStrings of [true, false]) {
      const copy = await new Workbook().xlsx.load(
        await modelCopy.xlsx.writeBuffer({ useSharedStrings }),
      );
      const cell = copy.getWorksheet().getCell('A1');
      check(cell);
      assert.equal(cell.numFmt, '0.00');
    }
  }
  const ignored = await new Workbook().xlsx.load(input('<c r="A1"/>'), {
    ignoreNodes: ['hyperlinks'],
  });
  assert.equal(ignored.getWorksheet().getCell('A1').value, null);
});

test('absent sources cannot allocate a linked cell and failed replacements preserve the workbook', async () => {
  const input = await linkedInput();
  const limits = { maxCells: 1 };
  for (const raw of ['', '<c r="B1"/>']) {
    const book = await new Workbook().xlsx.load(input(raw), { limits });
    assert.equal(book.getWorksheet().findCell('A1'), undefined);
  }
  // Without a cached result the label is empty.
  const formula = await new Workbook().xlsx.load(input('<c r="A1"><f>1+1</f></c>'), { limits });
  assert.deepEqual(formula.getWorksheet().getCell('A1').value, { formula: '1+1', ...link });
  const book = new Workbook();
  const held = book.addWorksheet('Keep');
  held.getCell('B2').value = 'untouched';
  await assert.rejects(book.xlsx.load(input('<c r="A1"/><c r="B1"/>'), { limits }), {
    code: 'LIMIT',
    limit: 'maxCells',
  });
  assert.equal(book.getWorksheet(), held);
  assert.equal(held.getCell('B2').value, 'untouched');
});

test('import the exact blank ExcelJS hyperlink model and reject incomplete or unsafe replacements', () => {
  const cell = new Workbook().addWorksheet().getCell('A1');
  const model = {
    address: 'A1',
    type: ValueType.Hyperlink,
    style: {},
    ...link,
    text: undefined,
    value: undefined,
  };
  cell.model = model;
  check(cell);
  const { text, ...withoutText } = model;
  const { value, ...withoutValue } = model;
  for (const malformed of [
    withoutText,
    withoutValue,
    { ...model, value: 'discarded' },
    { ...model, hyperlink: 'bad\u0001link' },
  ]) {
    assert.throws(() => {
      cell.model = malformed;
    });
    check(cell);
  }
  // A value without a label shows its target.
  cell.value = { ...link, text: undefined };
  assert.equal(cell.text, link.hyperlink);
});

test('empty link labels and zero rich-text runs survive document and streaming writers', async () => {
  for (const streaming of [false, true])
    for (const useSharedStrings of [false, true]) {
      const writer = streaming
        ? new stream.xlsx.WorkbookWriter({ useSharedStrings })
        : new Workbook();
      const row = writer.addWorksheet('Labels').addRow([link, { ...link, text: { richText: [] } }]);
      if (streaming) {
        row.commit();
        await writer.commit();
      }
      const bytes = streaming
        ? writer.stream.read()
        : await writer.xlsx.writeBuffer({ useSharedStrings });
      const copy = await new Workbook().xlsx.load(bytes);
      check(copy.getWorksheet().getCell('A1'));
      check(copy.getWorksheet().getCell('B1'));
    }
});
