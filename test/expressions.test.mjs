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

test('expression getters reflect assignment, cached Dates cannot mutate the stored result', () => {
  const cell = new Workbook().addWorksheet().getCell('A1');
  const original = new Date('2024-01-01T12:00:00Z');
  cell.value = { formula: 'DATE(2024,1,1)+0.5', result: original };
  original.setUTCFullYear(2026);
  cell.result.setUTCFullYear(2027);
  assert.equal(cell.formula, 'DATE(2024,1,1)+0.5');
  assert.equal(cell.result.getUTCFullYear(), 2024);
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
