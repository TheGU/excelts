import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook, ValueType, stream } from 'excelts';
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';

const path = 'xl/worksheets/sheet1.xml';
const link = { hyperlink: 'https://example.org/data?a=1&b=2', tooltip: 'View & edit' };
const labels = [0, false, 12.5, true, '0', 'false'];
function check(sheet) {
  labels.forEach((text, i) => {
    const cell = sheet.getCell(1, i + 1);
    assert.equal(cell.type, ValueType.Hyperlink);
    assert.deepEqual(cell.value, { text, ...link });
    assert.equal(cell.text, String(text));
    assert.equal(cell.html, String(text));
    assert.equal(cell.toCsvString(), link.hyperlink);
    assert.equal(cell.model.text, text);
  });
}

test('linked numbers and booleans stay typed across models, XLSX string modes and streaming output', async () => {
  for (const useSharedStrings of [false, true]) {
    for (const streaming of [false, true]) {
      const book = streaming
        ? new stream.xlsx.WorkbookWriter({ useSharedStrings })
        : new Workbook();
      const sheet = book.addWorksheet('Links');
      sheet.addRow(labels.map((text) => ({ text, ...link })));
      check(sheet);
      const bytes = streaming
        ? await book.commit().then(() => book.stream.read())
        : await book.xlsx.writeBuffer({ useSharedStrings });
      const xml = strFromU8(unzipSync(bytes)[path]);
      assert.match(xml, /<c r="A1"><v>0<\/v><\/c>/);
      assert.match(xml, /<c r="B1" t="b"><v>0<\/v><\/c>/);
      const loaded = await new Workbook().xlsx.load(bytes);
      check(loaded.getWorksheet());
      const copy = new Workbook();
      copy.model = loaded.model;
      check(copy.getWorksheet());
      const again = await new Workbook().xlsx.load(
        await copy.xlsx.writeBuffer({ useSharedStrings: !useSharedStrings }),
      );
      check(again.getWorksheet());
      assert.equal(
        new TextDecoder().decode(await again.csv.writeBuffer()),
        labels.map(() => link.hyperlink).join(','),
      );
    }
  }
});

test('hyperlink labels reject nonfinite numbers and unsupported objects before replacing a live value', () => {
  const cell = new Workbook().addWorksheet().getCell('A1');
  const original = { ...link, text: false };
  cell.value = original;
  const detached = cell.value;
  detached.text = 99;
  let coerced = false;
  for (const text of [
    Infinity,
    -Infinity,
    NaN,
    new Date(NaN),
    null,
    undefined,
    {},
    [],
    {
      toString() {
        coerced = true;
        return 'bad';
      },
    },
  ]) {
    assert.throws(() => {
      cell.value = { ...link, text };
    });
    assert.throws(() => {
      cell.model = { ...cell.model, text };
    });
    assert.deepEqual(cell.value, original);
  }
  assert.equal(coerced, false);
  assert.throws(() => {
    cell.value = { text: 0, hyperlink: '' };
  });
  assert.deepEqual(cell.value, original);
});

test('a numeric hyperlink imported from XML respects ignored sections and invalid values roll back', async () => {
  const source = new Workbook();
  source.addWorksheet('Data').getCell('A1').value = { text: 'link', ...link };
  const files = unzipSync(await source.xlsx.writeBuffer());
  const xml = strFromU8(files[path]);
  function edit(raw) {
    files[path] = strToU8(xml.replace(/<c r="A1"[\s\S]*?<\/c>/, raw));
    return zipSync(files);
  }
  const numeric = edit('<c r="A1"><v>0</v></c>');
  const book = await new Workbook().xlsx.load(numeric);
  const held = book.getWorksheet();
  assert.deepEqual(held.getCell('A1').value, { text: 0, ...link });
  const plain = await new Workbook().xlsx.load(numeric, { ignoreNodes: ['hyperlinks'] });
  assert.equal(plain.getWorksheet().getCell('A1').value, 0);
  // The label repeats the result as in ExcelJS. The expression stays beside it.
  const formula = await new Workbook().xlsx.load(edit('<c r="A1"><f>1+2</f><v>3</v></c>'));
  assert.deepEqual(formula.getWorksheet().getCell('A1').value, {
    formula: '1+2',
    result: 3,
    text: 3,
    ...link,
  });
  for (const [raw, text] of [
    ['<c r="A1" t="e"><v>INVALID!</v></c>', 'INVALID!'],
    ['<c r="A1"><v>Infinity</v></c>', ''],
  ]) {
    const other = await new Workbook().xlsx.load(edit(raw));
    assert.deepEqual(other.getWorksheet().getCell('A1').value, { text, ...link });
  }
  for (const raw of ['<c r="A1" t="b"><v>INVALID!</v></c>', '<c r="A1" t="s"><v>9</v></c>']) {
    await assert.rejects(book.xlsx.load(edit(raw)), { name: 'XlsxReadError' });
    assert.equal(book.getWorksheet(), held);
    assert.deepEqual(held.getCell('A1').value, { text: 0, ...link });
  }
});
