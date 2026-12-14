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

test('date serials and date1904 setting are serialized', async () => {
  for (const date1904 of [false, true]) {
    const book = new Workbook();
    book.properties.date1904 = date1904;
    const sheet = book.addWorksheet();
    sheet.getCell('A1').value = new Date(Date.UTC(1900, 1, 28));
    sheet.getCell('A2').value = new Date(Date.UTC(1900, 2, 1));
    sheet.getCell('A3').value = new Date(Date.UTC(1904, 0, 1));
    sheet.getCell('A4').value = new Date(Date.UTC(2024, 0, 2, 3, 4, 5));
    const files = await parts(book);
    const xml = files['xl/worksheets/sheet1.xml'];
    const serials = Array.from(xml.matchAll(/<v>([^<]+)<\/v>/g), (match) => Number(match[1]));
    assert.deepEqual(serials.slice(0, 3), date1904 ? [-1402, -1401, 0] : [59, 61, 1462]);
    assert.ok(Math.abs(serials[3] - ((date1904 ? 43831 : 45293) + 11045 / 86400)) < 1e-9);
    assert.equal(files['xl/workbook.xml'].includes('date1904="1"'), date1904);
  }
});

test('invalid dates are rejected and assigned dates are cloned', () => {
  const book = new Workbook();
  const cell = book.addWorksheet().getCell('A1');
  const invalid = new Date(NaN);
  assert.throws(() => (cell.value = invalid));
  const date = new Date(Date.UTC(2024, 0, 2));
  cell.value = date;
  date.setUTCFullYear(2025);
  cell.value.setUTCFullYear(2026);
  assert.equal(cell.value.toISOString(), '2024-01-02T00:00:00.000Z');
});
