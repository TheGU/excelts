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

test('time-only serials, formula caches and number formats survive two saves in both calendars', async () => {
  for (const date1904 of [false, true]) {
    const book = new Workbook();
    book.properties.date1904 = date1904;
    const sheet = book.addWorksheet('Clock');
    const times = [0, 0.5, 45_296_123 / 86_400_000, 86_399_999 / 86_400_000];
    for (const [index, serial] of times.entries()) {
      const row = sheet.addRow([serial, { formula: 'A' + (index + 1), result: serial }, serial]);
      row.getCell(1).numFmt = row.getCell(2).numFmt = 'hh:mm:ss.000';
    }
    let bytes = await book.xlsx.writeBuffer();
    for (let pass = 0; pass < 2; pass++) {
      const loaded = await new Workbook().xlsx.load(bytes);
      const clock = loaded.getWorksheet();
      for (const [index, serial] of times.entries()) {
        const row = clock.getRow(index + 1);
        const expected = new Date(
          (date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30)) +
            Math.round(serial * 86_400_000),
        );
        assert.deepEqual(row.getCell(1).value, expected);
        assert.equal(row.getCell(1).numFmt, 'hh:mm:ss.000');
        assert.deepEqual(row.getCell(2).result, expected);
        assert.equal(row.getCell(3).value, serial);
      }
      bytes = await loaded.xlsx.writeBuffer();
    }
  }
});

test('clock values are copied and serialize as fractions without admitting arbitrary 1899 dates', async () => {
  const book = new Workbook();
  const cell = book.addWorksheet().getCell('A1');
  const noon = new Date('1899-12-30T12:00:00Z');
  cell.numFmt = 'hh:mm:ss';
  cell.value = noon;
  noon.setUTCHours(13);
  assert.equal(cell.value.toISOString(), '1899-12-30T12:00:00.000Z');
  for (const invalid of ['1899-12-29T23:59:59.999Z', '1899-12-31T00:00:00Z']) {
    assert.throws(() => {
      cell.value = new Date(invalid);
    }, RangeError);
  }
  const files = await parts(book);
  assert.match(files['xl/worksheets/sheet1.xml'], /<v>0\.5<\/v>/);
});

test('numeric serials that would alias a clock or round into another day stay numeric', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const serials = [-1, -0.5, 1 - Number.EPSILON, 60, 60.5];
  const row = sheet.addRow(serials);
  row.eachCell((cell) => {
    cell.numFmt = 'hh:mm:ss';
  });
  const loaded = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(loaded.getWorksheet().getRow(1).values.slice(1), serials);
});
