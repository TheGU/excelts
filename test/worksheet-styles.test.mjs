import assert from 'node:assert/strict';
import { Readable } from 'node:stream';
import test from 'node:test';
import { unzipSync } from 'fflate';
import { stream, Workbook } from '@thegu/excelts';

const date = new Date('2025-01-09T00:00:00Z');
async function fixture(date1904 = false, format = '0.00') {
  const book = new Workbook();
  book.properties.date1904 = date1904;
  const sheet = book.addWorksheet();
  sheet.addRow([42, date]);
  sheet.getCell('A1').font = { bold: true };
  sheet.getCell('A1').numFmt = format;
  sheet.getCell('B1').numFmt = 'yyyy-mm-dd';
  sheet.getRow(3).font = { italic: true };
  sheet.getCell('A3').value = 7;
  const bytes = await book.xlsx.writeBuffer();
  return { bytes, xml: unzipSync(bytes)['xl/worksheets/sheet1.xml'] };
}
function direct(workbook, xml, options = {}, key = 'iterator') {
  return new stream.xlsx.WorksheetReader({
    workbook,
    id: 1,
    [key]: Readable.from([xml]),
    options: { worksheets: 'emit', ...options },
  });
}
async function rows(reader) {
  const found = [];
  for await (const row of reader) found.push(row);
  return found;
}
for (const date1904 of [false, true]) {
  test(
    'direct cell and row styles follow the cached owner using the ' +
      (date1904 ? '1904' : '1900') +
      ' calendar',
    async () => {
      const { bytes, xml } = await fixture(date1904);
      const owner = new stream.xlsx.WorkbookReader(Readable.from([bytes]), { styles: 'cache' });
      await owner.read();
      for (const key of ['entry', 'iterator'])
        for (const options of [{}, { styles: 'cache' }, { styles: 'ignore' }]) {
          const [first, third] = await rows(direct(owner, xml, options, key));
          assert.equal(first.getCell(1).value, 42);
          assert.equal(first.getCell(1).numFmt, '0.00');
          assert.equal(first.getCell(1).font.bold, true);
          assert.deepEqual(first.getCell(2).value, date);
          assert.equal(first.getCell(2).numFmt, 'yyyy-mm-dd');
          assert.equal(third.font.italic, true);
          assert.equal(third.getCell(1).font.italic, true);
        }
      await owner.read(Readable.from([bytes]), { styles: 'ignore' });
      const events = [];
      await direct(owner, xml, { styles: 'cache' })
        .on('row', (row) => events.push(row))
        .read();
      assert.equal(events[0].getCell(1).font?.bold, undefined);
      assert.equal(events[0].getCell(2).value, date1904 ? 44204 : 45666);
      assert.equal(events[1].font?.italic, undefined);
    },
  );
}

test('standalone style and calendar selection happens on first read and survives owner reuse', async () => {
  const first = await fixture();
  const second = await fixture(true, '0.000');
  const owner = new stream.xlsx.WorkbookReader(Readable.from([first.bytes]), { styles: 'cache' });
  await owner.read();
  const pending = direct(owner, second.xml);
  await owner.read(Readable.from([second.bytes]));
  const [current] = await rows(pending);
  assert.equal(current.getCell(1).numFmt, '0.000');
  assert.deepEqual(current.getCell(2).value, date);
  await owner.read(Readable.from([first.bytes]));
  assert.equal(current.getCell(1).numFmt, '0.000');
  assert.equal((await rows(direct(owner, first.xml)))[0].getCell(1).numFmt, '0.00');
});

test('cached standalone styles validate IDs while plain owners require explicit style selection', async () => {
  const { bytes } = await fixture();
  const owner = new stream.xlsx.WorkbookReader(Readable.from([bytes]), { styles: 'cache' });
  await owner.read();
  for (const index of ['999', '-1', '1.0', 'abc']) {
    const xml =
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" s="' +
      index +
      '"><v>42</v></c></row></sheetData></worksheet>';
    const styled = direct(owner, xml, { styles: 'ignore' });
    // An index past the last record leaves the cell unstyled, as in ExcelJS.
    if (index === '999') {
      const [row] = await rows(styled);
      assert.equal(row.getCell(1).value, 42);
      assert.equal(row.getCell(1).numFmt, undefined);
    } else await assert.rejects(styled.read(), { code: 'DATA' });
    await assert.rejects(direct(new Workbook(), xml, { styles: 'cache' }).read(), { code: 'DATA' });
    assert.equal((await rows(direct(new Workbook(), xml)))[0].getCell(1).value, 42);
  }
});

test('link scans skip styles and reader cells never call an unrelated style provider', async () => {
  const { xml } = await fixture();
  const owner = new Workbook();
  Object.defineProperty(owner, 'styles', {
    configurable: true,
    get() {
      throw new Error('unexpected lookup');
    },
  });
  await direct(owner, xml, { worksheets: 'ignore', hyperlinks: 'cache' }).read();
  Object.defineProperty(owner, 'styles', {
    value: {
      getStyleModel() {
        throw new Error('unexpected callback');
      },
    },
  });
  assert.equal((await rows(direct(owner, xml)))[0].getCell(1).value, 42);
});
