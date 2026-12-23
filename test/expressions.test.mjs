import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook } from 'excelts';
import { unzipSync, strFromU8 } from 'fflate';

test('only explicit formulas produce expressions, with correctly typed caches', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet();
  sheet.addRow([
    '=A2',
    { formula: '1-1', result: 0 },
    { formula: '1<0', result: false },
    { formula: '"A"&"B"', result: 'AB' },
    { formula: 'SUM(B1)' },
    { formula: 'DATE(2024,1,1)', result: new Date('2024-01-01Z') },
  ]);
  const archive = unzipSync(await book.xlsx.writeBuffer());
  const xml = strFromU8(archive['xl/worksheets/sheet1.xml']);
  assert.equal(xml.match(/<f>/g).length, 5);
  assert.match(xml, /<f>1-1<\/f><v>0<\/v>/);
  assert.match(xml, /t="b"><f>1&lt;0<\/f><v>0<\/v>/);
  assert.match(xml, /t="str"><f>"A"&amp;"B"<\/f><v>AB<\/v>/);
  assert.match(xml, /<f>SUM\(B1\)<\/f><\/c>/);
  assert.match(xml, /<f>DATE\(2024,1,1\)<\/f><v>45292<\/v>/);
  assert.match(strFromU8(archive['xl/workbook.xml']), /fullCalcOnLoad="1"/);
});
test('hyperlink relationships are local to their worksheet and have escaped targets', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet();
  const link = {
    text: 'Report',
    hyperlink: 'https://example.org/?a=1&b=2',
    tooltip: 'Guide "one"',
  };
  sheet.addRow([link]);
  link.text = 'Different';
  assert.equal(sheet.getCell('A1').value.text, 'Report');
  book.addWorksheet().addRow(['https://example.org']);
  const zip = unzipSync(await book.xlsx.writeBuffer());
  const path = 'xl/worksheets/_rels/sheet1.xml.rels';
  assert.match(
    strFromU8(zip[path]),
    /Target="https:\/\/example.org\/\?a=1&amp;b=2" TargetMode="External"/,
  );
  assert.match(strFromU8(zip['xl/worksheets/sheet1.xml']), /tooltip="Guide &quot;one&quot;"/);
  assert.equal(zip['xl/worksheets/_rels/sheet2.xml.rels'], undefined);
  sheet.getCell('A1').value = null;
  assert.equal(unzipSync(await book.xlsx.writeBuffer())[path], undefined);
});
test('bad formulas, caches and link schemes cannot replace an existing cell', () => {
  const cell = new Workbook().addWorksheet().getCell('A1');
  cell.value = 'old';
  for (const value of [
    { formula: '' },
    { formula: '=1' },
    { formula: 'A1', result: Infinity },
    { formula: '1', result: {} },
    { formula: '1', date1904: 'false' },
    { text: 'bad', hyperlink: 'file:///tmp/a' },
    { text: 'bad', hyperlink: 'javascript:x' },
    { formula: 'A1', text: 'both', hyperlink: 'https://example.org' },
  ]) {
    assert.throws(() => {
      cell.value = value;
    });
    assert.equal(cell.value, 'old');
  }
});

test('expression getters retain the assigned Date inside a fresh formula record', () => {
  const cell = new Workbook().addWorksheet().getCell('A1');
  const original = new Date('2024-01-01T12:00:00Z');
  cell.value = { formula: 'DATE(2024,1,1)+0.5', result: original };
  original.setUTCFullYear(2026);
  assert.equal(cell.value.result, original);
  assert.equal(cell.result.getUTCFullYear(), 2026);
  cell.result.setUTCFullYear(2027);
  assert.equal(cell.formula, 'DATE(2024,1,1)+0.5');
  assert.equal(cell.result.getUTCFullYear(), 2027);
  assert.equal(original.getUTCFullYear(), 2027);
  cell.value = { text: 'Support', hyperlink: 'mailto:hello@example.org' };
  assert.equal(cell.formula, undefined);
  assert.equal(cell.result, undefined);
  assert.equal(cell.hyperlink, 'mailto:hello@example.org');
  assert.throws(() => {
    cell.value = Object.create({ formula: '1+1' });
  });
  cell.value = '=1+1';
  assert.equal(cell.hyperlink, undefined);
  assert.equal(cell.formula, undefined);
});

test('formula, shared formula and hyperlink reads are independent editable copies', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const master = sheet.getCell('A1');
  const follower = sheet.getCell('A2');
  const link = sheet.getCell('C1');
  const input = { formula: 'B1*2', shareType: 'shared', ref: 'A1:A2', result: 3 };
  master.value = input;
  follower.value = { sharedFormula: 'A1', result: 2 };
  link.value = { text: 'Old', hyperlink: 'https://example.org', tooltip: 'Original' };
  input.formula = 'B1*4';
  const formula = master.value;
  const shared = follower.value;
  const record = link.value;
  assert.notEqual(master.value, formula);
  assert.notEqual(follower.value, shared);
  assert.notEqual(link.value, record);
  formula.formula = '=B1*3';
  shared.result = false;
  record.hyperlink = 'file:///tmp/private';
  assert.equal(master.formula, 'B1*2');
  assert.equal(follower.result, 2);
  assert.equal(link.hyperlink, 'https://example.org');
  assert.throws(() => {
    master.value = formula;
  });
  assert.throws(() => {
    link.value = record;
  });
  formula.formula = 'B1*3';
  formula.result = 0;
  record.text = 'Updated';
  record.tooltip = 'Go';
  record.hyperlink = 'https://example.org/new';
  master.value = formula;
  follower.value = shared;
  link.value = record;
  const copy = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  assert.equal(copy.getCell('A1').result, 0);
  assert.equal(copy.getCell('A2').formula, 'B2*3');
  assert.equal(copy.getCell('A2').result, false);
  assert.deepEqual(copy.getCell('C1').value, record);
});
