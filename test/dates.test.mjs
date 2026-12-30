import assert from 'node:assert/strict';
import test from 'node:test';
import ExcelTS, { Workbook } from '@thegu/excelts';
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

test('live dates share edits across rows, formula fills, columns and merged followers', () => {
  const sheet = new Workbook().addWorksheet();
  const stamp = new Date(Date.UTC(2020, 0, 2));
  sheet.addRow([stamp, stamp, { formula: 'A1', result: stamp }, new Date(stamp)]);
  sheet.getColumn(5).values = [stamp, stamp];
  sheet.fillFormula('F1:F2', 'A1', [stamp, stamp]);
  sheet.mergeCells('A1:A2');
  sheet.getCell('F2').value.result.setUTCFullYear(2025);
  for (const value of [
    sheet.getCell('A1').value,
    sheet.getRow(1).values[2],
    sheet.getRow(2).values[1],
    sheet.getSheetValues()[2][1],
    sheet.getColumn(5).values[2],
    sheet.getCell('C1').result,
    sheet.getCell('F1').result,
    sheet.getCell('F2').result,
  ])
    assert.equal(value, stamp);
  assert.equal(sheet.getCell('A1').toCsvString(), '2025-01-02T00:00:00.000Z');
  assert.equal(sheet.getCell('D1').value.getUTCFullYear(), 2020);
});

test('model dates stay linked across values, results and validation bounds inside each copy', () => {
  for (const reverse of [false, true]) {
    const book = new Workbook();
    const first = book.addWorksheet('One'),
      second = book.addWorksheet('Two');
    const [cells, rules] = reverse ? [second, first] : [first, second];
    const stamp = new Date(Date.UTC(2020, 0, 2));
    cells.addRow([stamp, { formula: 'A1', result: stamp }, new Date(stamp)]);
    rules.getCell('A1').dataValidation = { type: 'date', operator: 'equal', formulae: [stamp] };
    const model = book.model;
    const row = model.worksheets[Number(reverse)].rows[0];
    const bound = model.worksheets[Number(!reverse)].dataValidations.A1.formulae[0];
    assert.equal(row.cells[0].value, bound);
    assert.equal(row.cells[1].result, bound);
    assert.notEqual(stamp, bound);
    const copy = new Workbook();
    copy.model = model;
    const edited = copy.getWorksheet(rules.name).getCell('A1').dataValidation.formulae[0];
    edited.setUTCFullYear(2025);
    const sheet = copy.getWorksheet(cells.name);
    assert.equal(sheet.getCell('A1').value, edited);
    assert.equal(sheet.getCell('B1').result, edited);
    for (const value of [stamp, bound, sheet.getCell('C1').value])
      assert.equal(value.getUTCFullYear(), 2020);
  }
});

test('a previously copied validation bound cannot bypass cell date checks', () => {
  const book = new Workbook();
  const rule = book.addWorksheet('Bound').getCell('A1');
  const cell = book.addWorksheet('Date').getCell('A1');
  const date = new Date(Date.UTC(2020, 0, 2));
  rule.dataValidation = { type: 'date', operator: 'equal', formulae: [date] };
  cell.value = date;
  const model = book.model;
  model.worksheets[0].dataValidations.A1.formulae[0].setTime(NaN);
  assert.throws(() => (book.model = model), /Invalid (date|validation formula)/);
  assert.equal(book.getWorksheet('Date').getCell('A1'), cell);
  date.setTime(NaN);
  assert.throws(() => book.model, /Invalid (date|validation formula)/);
});

test('invalid direct and cached date edits block capture and export until repaired', async () => {
  for (const cached of [false, true]) {
    const book = new Workbook();
    const cell = book.addWorksheet().getCell('A1');
    const date = new Date(Date.UTC(2020, 0, 2));
    cell.value = cached ? { formula: 'TODAY()', result: date } : date;
    cell.numFmt = 'yyyy-mm-dd';
    date.setTime(NaN);
    assert.throws(() => cell.model, /Invalid date/);
    await assert.rejects(book.xlsx.writeBuffer(), /Invalid date/);
    await assert.rejects(book.csv.writeBuffer(), /Invalid date/);
    date.setTime(Date.UTC(2026, 0, 2));
    const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
    const imported = copy.getWorksheet().getCell('A1');
    const edited = cached ? imported.result : imported.value;
    assert.deepEqual(edited, date);
    edited.setUTCFullYear(2030);
    const second = await new Workbook().xlsx.load(await copy.xlsx.writeBuffer());
    const saved = second.getWorksheet().getCell('A1');
    assert.equal((cached ? saved.result : saved.value).getUTCFullYear(), 2030);
  }
});

test('stream rows validate dates at commit and freeze both values and results', async () => {
  const stamp = new Date(Date.UTC(2020, 0, 2));
  const failed = new ExcelTS.stream.xlsx.WorkbookWriter();
  const row = failed.addWorksheet().addRow([{ formula: 'TODAY()', result: stamp }]);
  stamp.setTime(NaN);
  assert.throws(() => row.commit(), /Invalid date/);
  await assert.rejects(failed.commit(), /Invalid date/);
  assert.equal(failed.stream.read().length, 0);
  stamp.setTime(Date.UTC(2020, 0, 2));
  const writer = new ExcelTS.stream.xlsx.WorkbookWriter({ useStyles: true });
  const valid = writer.addWorksheet().addRow([stamp, { formula: 'A1', result: stamp }]);
  valid.getCell(1).numFmt = valid.getCell(2).numFmt = 'yyyy-mm-dd';
  stamp.setUTCFullYear(2025);
  valid.commit();
  stamp.setUTCFullYear(2030);
  await writer.commit();
  const copy = await new Workbook().xlsx.load(writer.stream.read());
  assert.equal(copy.getWorksheet().getCell('A1').value.getUTCFullYear(), 2025);
  assert.equal(copy.getWorksheet().getCell('B1').result.getUTCFullYear(), 2025);
});

test('invalid dates are rejected and assigned dates stay editable', () => {
  const book = new Workbook();
  const cell = book.addWorksheet().getCell('A1');
  const invalid = new Date(NaN);
  assert.throws(() => (cell.value = invalid));
  const date = new Date(Date.UTC(2024, 0, 2));
  cell.value = date;
  date.setUTCFullYear(2025);
  assert.equal(cell.value, date);
  assert.equal(cell.value.getUTCFullYear(), 2025);
  cell.value.setUTCFullYear(2026);
  assert.equal(date.toISOString(), '2026-01-02T00:00:00.000Z');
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

test('live clock values serialize as fractions and other 1899 dates as their serials', async () => {
  const book = new Workbook();
  const cell = book.addWorksheet().getCell('A1');
  const noon = new Date('1899-12-30T12:00:00Z');
  cell.numFmt = 'hh:mm:ss';
  cell.value = noon;
  noon.setUTCHours(18);
  assert.equal(cell.value.toISOString(), '1899-12-30T18:00:00.000Z');
  for (const outside of ['1899-12-29T00:00:00Z', '1899-12-31T00:00:00Z']) {
    cell.value = new Date(outside);
    assert.deepEqual(cell.value, new Date(outside));
  }
  cell.value = noon;
  const files = await parts(book);
  assert.match(files['xl/worksheets/sheet1.xml'], /<v>0\.75<\/v>/);
});

test('negative serials are earlier dates and ambiguous serials stay numeric', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const serials = [-1, -0.5, 1 - Number.EPSILON, 60, 60.5];
  const row = sheet.addRow(serials);
  row.eachCell((cell) => {
    cell.numFmt = 'hh:mm:ss';
  });
  const loaded = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(loaded.getWorksheet().getRow(1).values.slice(1), [
    new Date('1899-12-29T00:00:00Z'),
    new Date('1899-12-29T12:00:00Z'),
    ...serials.slice(2),
  ]);
});
