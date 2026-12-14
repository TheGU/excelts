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
