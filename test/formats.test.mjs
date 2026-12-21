import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook } from 'excelts';
import { strFromU8, unzipSync } from 'fflate';

async function parts(book) {
  const archive = unzipSync(await book.xlsx.writeBuffer());
  return Object.fromEntries(
    Object.entries(archive).map(([name, bytes]) => [name, strFromU8(bytes)]),
  );
}

test('number formats serialize with deduplicated styles and escaped custom formats', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Formats');
  sheet.getCell('A1').value = 1.25;
  sheet.getCell('A1').numFmt = '0.00';
  sheet.getCell('A2').value = 0.25;
  sheet.getCell('A2').numFmt = '0.00%';
  sheet.getCell('A3').numFmt = '0.00%';
  sheet.getCell('A4').numFmt = '0.00 & "x"';
  sheet.getCell('A5').numFmt = '0.00 & "x"';

  const data = await parts(book);
  const sheetXml = data['xl/worksheets/sheet1.xml'];
  const ids = Array.from(sheetXml.matchAll(/<c r="A[1-5]" s="(\d+)"/g), (match) => match[1]);
  assert.deepEqual(ids, ['1', '2', '2', '3', '3']);
  const styles = data['xl/styles.xml'];
  const formats = [
    ...styles.matchAll(/<numFmt\b[^>]*numFmtId="(\d+)"[^>]*formatCode="([^"]*)"[^>]*\/>/g),
  ];
  assert.equal(formats.length, 1);
  assert.equal(formats[0][1], '164');
  assert.equal(formats[0][2], '0.00 &amp; &quot;x&quot;');
  assert.match(styles, /<numFmts count="1">/);
  assert.match(styles, /numFmtId="2"/);
  assert.match(styles, /numFmtId="10"/);
  assert.match(styles, /<cellXfs count="4">/);
  assert.match(
    data['xl/_rels/workbook.xml.rels'],
    /Type="http:\/\/schemas\.openxmlformats\.org\/officeDocument\/2006\/relationships\/styles" Target="styles\.xml"/,
  );
  assert.match(
    data['[Content_Types].xml'],
    /PartName="\/xl\/styles\.xml" ContentType="application\/vnd\.openxmlformats-officedocument\.spreadsheetml\.styles\+xml"/,
  );
});

test('style assignments preserve immutable independent snapshots and share equal XML records', async () => {
  const book = new Workbook();
  const s = book.addWorksheet();
  const style = {
    font: { name: 'A&B', color: { argb: 'FF123456' }, bold: true },
    alignment: { horizontal: 'center', vertical: 'middle', wrapText: true },
    fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEDCBA0' } },
  };
  const a = s.getCell('A1'),
    b = s.getCell('B1');
  a.style = style;
  b.style = { ...style, font: { bold: true, color: { argb: 'FF123456' }, name: 'A&B' } };
  style.font.color.argb = '00000000';
  assert.equal(a.font.color.argb, 'FF123456');
  assert.throws(() => {
    a.style.font.bold = false;
  }, TypeError);
  const xml = (await parts(book))['xl/styles.xml'];
  assert.match(xml, /<fonts count="2">/);
  assert.match(xml, /<fills count="3">/);
  assert.match(xml, /<cellXfs count="2">/);
  assert.match(xml, /name val="A&amp;B"/);
  assert.match(xml, /vertical="center"/);
  a.font = { italic: true };
  assert.equal(b.font.bold, true);
  assert.equal(a.fill.fgColor.argb, 'FFEDCBA0');
  assert.throws(() => {
    a.font = { color: { argb: 'bad' } };
  });
  assert.throws(() => {
    a.alignment = { horizontal: 'wrong' };
  });
  assert.equal(a.font.italic, true);
});

test('cell style fields update one owner and survive direct property edits', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const a = sheet.getCell('A1');
  const b = sheet.getCell('B1');
  const style = a.style;
  assert.notEqual(style, b.style);
  const font = { name: 'Arial', size: 12 };
  style.font = font;
  style.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFF0000' } };
  style.alignment = { horizontal: 'center' };
  style.border = { left: { style: 'thin' } };
  style.numFmt = '0.00';
  style.protection = { locked: false };
  a.value = 3;
  font.size = 20;
  assert.equal(a.font.size, 12);
  assert.equal(b.font, undefined);
  assert.throws(() => {
    style.font = { size: -1 };
  }, RangeError);
  assert.equal(a.font.name, 'Arial');
  a.numFmt = '0.000';
  assert.equal(style.numFmt, '0.000');
  assert.equal(style, a.style);
  assert.deepEqual(structuredClone(style), { ...style });
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const c = copy.getWorksheet().getCell('A1');
  assert.equal(c.numFmt, '0.000');
  assert.equal(c.font.name, 'Arial');
  assert.equal(c.fill.fgColor.argb, 'FFFF0000');
  assert.equal(c.border.left.style, 'thin');
  assert.equal(c.protection.locked, false);
  assert.equal(c.alignment.horizontal, 'center');
  a.style = { font: { bold: true } };
  assert.notEqual(a.style, style);
  style.font = { italic: true };
  assert.equal(a.font.bold, true);
  assert.equal(a.font.italic, undefined);
});

test('merged followers share editable style fields only while linked', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.mergeCells('A4:B5');
  const follower = sheet.getCell('B5');
  const master = sheet.getCell('A4');
  const shared = follower.style;
  assert.equal(shared, master.style);
  shared.font = { name: 'Arial', size: 12 };
  assert.equal(master.font, shared.font);
  assert.equal(master.style, shared);
  sheet.unMergeCells('A4');
  assert.equal(shared, master.style);
  assert.notEqual(shared, follower.style);
  assert.equal(follower.style.font, undefined);
  follower.style.font = { italic: true };
  assert.equal(master.style.font.name, 'Arial');
  sheet.mergeCellsWithoutStyle('A4:B5');
  follower.style.font = { bold: true };
  assert.notEqual(master.style, follower.style);
  assert.equal(master.font.name, 'Arial');
  assert.equal(follower.font.bold, true);
});

test('one field change preserves other style references and axis updates stay visible', () => {
  const sheet = new Workbook().addWorksheet();
  const cell = sheet.getCell('A1');
  cell.value = 1;
  const style = cell.style;
  style.font = { bold: true };
  const font = style.font;
  style.numFmt = '0.00';
  assert.equal(style.font, font);
  sheet.getRow(1).font = { italic: true };
  assert.equal(cell.style, style);
  assert.equal(style.font.italic, true);
  sheet.getColumn(1).numFmt = '0%';
  assert.equal(cell.style, style);
  assert.equal(style.numFmt, '0%');
  assert.deepEqual(Object.keys(style).sort(), ['font', 'numFmt']);
  assert.equal(style.font.bold, undefined);
});
