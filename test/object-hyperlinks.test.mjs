import test from 'node:test';
import assert from 'node:assert/strict';
import { runInNewContext } from 'node:vm';
import { Workbook, ValueType, stream } from '@thegu/excelts';
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';

const url = 'https://example.org/notes';
const link = (text) => ({ text, hyperlink: url, tooltip: 'Read more' });
const instant = Date.UTC(2024, 3, 18, 12);
const rich = () => ({ richText: [{ text: 'See & ', font: { bold: true } }, { text: 'read' }] });
const labels = () => [new Date(instant), { error: '#REF!' }, rich()];

function check(sheet) {
  for (const [i, text] of labels().entries()) {
    const cell = sheet.getCell(1, i + 1);
    assert.equal(cell.type, ValueType.Hyperlink);
    assert.deepEqual(cell.value, link(text));
    assert.equal(cell.toCsvString(), url);
  }
  assert.equal(sheet.getCell('A1').text, String(new Date(instant)));
  assert.equal(sheet.getCell('B1').text, '#REF!');
  assert.equal(sheet.getCell('C1').text, 'See & read');
  assert.equal(sheet.getCell('C1').html, 'See &amp; read');
}

test('linked dates, errors and rich text keep their XML types, relationships and second reads', async () => {
  for (const date1904 of [false, true])
    for (const useSharedStrings of [false, true])
      for (const streaming of [false, true]) {
        const book = streaming
          ? new stream.xlsx.WorkbookWriter({ useSharedStrings, useStyles: true })
          : new Workbook();
        book.properties.date1904 = date1904;
        const sheet = book.addWorksheet('Notes');
        const row = sheet.addRow(labels().map(link));
        check(sheet);
        if (streaming) {
          row.commit();
          await book.commit();
        }
        const bytes = streaming
          ? book.stream.read()
          : await book.xlsx.writeBuffer({ useSharedStrings });
        const xml = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
        assert.ok(xml.includes('<v>' + (date1904 ? 43938.5 : 45400.5) + '</v>'));
        assert.match(xml, /<c r="B1" t="e"><v>#REF!<\/v><\/c>/);
        const copy = await new Workbook().xlsx.load(bytes);
        check(copy.getWorksheet());
        const again = await new Workbook().xlsx.load(
          await copy.xlsx.writeBuffer({ useSharedStrings: !useSharedStrings }),
        );
        check(again.getWorksheet());
        assert.equal(
          new TextDecoder().decode(await again.csv.writeBuffer()),
          [url, url, url].join(','),
        );
      }
});

test('linked labels share live edits with other cells and detach together in each model copy', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const inputs = labels();
  sheet.addRow(inputs.map(link));
  sheet.addRow(inputs);
  for (let col = 1; col <= 3; col++)
    assert.equal(sheet.getCell(1, col).value.text, sheet.getCell(2, col).value);
  sheet.getCell('A1').value.text.setUTCFullYear(2025);
  sheet.getCell('B1').value.text.error = '#N/A';
  sheet.getCell('C1').value.text.richText[1].text = 'save';
  const model = book.model;
  const [linked, plain] = model.worksheets[0].rows;
  for (const [index, cell] of linked.cells.entries()) {
    assert.equal(cell.text, plain.cells[index].value);
    assert.notEqual(cell.text, inputs[index]);
    assert.deepEqual(cell.text, inputs[index]);
  }
  const copy = new Workbook();
  copy.model = model;
  for (let col = 1; col <= 3; col++) {
    const value = copy.getWorksheet().getCell(1, col).value.text;
    assert.equal(value, copy.getWorksheet().getCell(2, col).value);
    assert.notEqual(value, linked.cells[col - 1].text);
    assert.deepEqual(value, inputs[col - 1]);
  }
  const saved = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(saved.getWorksheet().getCell('A1').value.text.getUTCFullYear(), 2025);
  assert.equal(saved.getWorksheet().getCell('B1').text, '#N/A');
  assert.equal(saved.getWorksheet().getCell('C1').text, 'See & save');
});

test('linked objects validate edits at capture and reject ambiguous or nested labels atomically', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const cell = sheet.getCell('A1');
  cell.value = link(runInNewContext('new Date(' + instant + ')'));
  for (const text of [
    new Date(NaN),
    { error: 'bad' },
    { richText: [{ text: {} }] },
    { error: '#N/A', richText: [] },
    { formula: '1+1' },
    link('self'),
    { sharedString: 0 },
  ]) {
    assert.throws(() => {
      cell.value = link(text);
    });
    assert.throws(() => {
      cell.model = { ...cell.model, text };
    });
    assert.equal(cell.value.text.getTime(), instant);
  }
  for (const [input, damage] of [
    [new Date(instant), (d) => d.setTime(NaN)],
    [{ error: '#REF!' }, (e) => (e.error = 'bad')],
    [rich(), (r) => (r.richText[0].text = {})],
  ]) {
    cell.value = link(input);
    damage(input);
    assert.throws(() => book.model);
    await assert.rejects(book.xlsx.writeBuffer());
    cell.value = link('fixed');
    await book.xlsx.writeBuffer();
  }
});

test('a link tooltip holds 255 characters unless a file already holds more', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const link = (length) => ({
    text: 'a',
    hyperlink: 'https://example.com',
    tooltip: 't'.repeat(length),
  });
  sheet.getCell('A2').value = link(255);
  for (const value of [link(256), { formula: 'B1', result: 'a', ...link(256) }])
    assert.throws(() => (sheet.getCell('A1').value = value), /tooltip.*255/);
  const image = book.addImage({ extension: 'png', base64: 'aW1hZ2U=' });
  const hyperlinks = { hyperlink: 'https://example.com', tooltip: 't'.repeat(256) };
  assert.throws(
    () =>
      sheet.addImage(image, { tl: { col: 2, row: 2 }, ext: { width: 5, height: 5 }, hyperlinks }),
    /tooltip.*255/,
  );
  assert.equal(sheet.getImages().length, 0);
  const files = unzipSync(await book.xlsx.writeBuffer());
  const path = 'xl/worksheets/sheet1.xml';
  files[path] = strToU8(strFromU8(files[path]).replace('t'.repeat(255), 't'.repeat(300)));
  const loaded = await new Workbook().xlsx.load(zipSync(files));
  const tab = loaded.getWorksheet();
  assert.equal(tab.getCell('A2').value.tooltip.length, 300);
  // Moving the cell keeps what it holds.
  tab.spliceRows(1, 0, []);
  assert.equal(tab.getCell('A3').value.tooltip.length, 300);
  tab.duplicateRow(3, 2, true);
  assert.equal(tab.getCell('A5').value.tooltip.length, 300);
  const saved = await new Workbook().xlsx.load(await loaded.xlsx.writeBuffer());
  assert.equal(saved.getWorksheet().getCell('A3').value.tooltip.length, 300);
  const copy = new Workbook();
  copy.model = loaded.model;
  assert.equal(copy.getWorksheet().getCell('A3').value.tooltip.length, 300);
});

const longTip = (length) => ({
  text: 'x',
  hyperlink: 'https://example.com',
  tooltip: 't'.repeat(length),
});

test('table edits keep a longer tooltip from a file', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  sheet.addTable({
    name: 'Links',
    ref: 'A1',
    columns: [{ name: 'a' }, { name: 'b' }],
    rows: [
      [1, 2],
      [longTip(255), 5],
      [7, 8],
    ],
  });
  const files = unzipSync(await book.xlsx.writeBuffer());
  const path = 'xl/worksheets/sheet1.xml';
  files[path] = strToU8(strFromU8(files[path]).replace('t'.repeat(255), 't'.repeat(300)));
  const source = zipSync(files);
  const edits = {
    removeRows: [(table) => table.removeRows(2, 1), 'A3', 'A1:B3', 'B3', 5],
    addRow: [(table) => table.addRow([10, 11], 0), 'A4', 'A1:B5', 'B5', 8],
    addColumn: [(table) => table.addColumn({ name: 'c' }, [1, 2, 3], 0), 'B3', 'A1:C4', 'C4', 8],
    ref: [(table) => (table.ref = 'D4'), 'D6', 'D4:E7', 'E7', 8],
  };
  for (const [name, [edit, link, ref, corner, value]] of Object.entries(edits)) {
    const loaded = await new Workbook().xlsx.load(source);
    const table = loaded.getWorksheet().getTable('Links');
    edit(table);
    table.commit();
    const saved = await new Workbook().xlsx.load(await loaded.xlsx.writeBuffer());
    const tab = saved.getWorksheet();
    assert.equal(tab.getCell(link).value.tooltip.length, 300, name);
    assert.equal(tab.getTable('Links').table.tableRef, ref, name);
    assert.equal(tab.getCell(corner).value, value, name);
    // A longer tip of the caller is still refused, here and in the draft.
    const before = JSON.stringify(tab.model);
    for (const pending of [
      (draft) => draft.addRow([longTip(299), 1]),
      (draft) => (draft.rows[0][0] = { formula: 'B1', result: 'x', ...longTip(299) }),
      (draft) => (draft.rows = [[1, longTip(301)]]),
    ]) {
      const draft = (await new Workbook().xlsx.load(await saved.xlsx.writeBuffer()))
        .getWorksheet()
        .getTable('Links');
      assert.throws(() => {
        pending(draft);
        draft.commit();
      }, /tooltip.*255/);
      assert.equal(JSON.stringify(draft.worksheet.model), before);
    }
  }
});

test('a refused tooltip in table rows or column headers leaves the sheet as it was', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  sheet.columns = [{ header: 'First', key: 'first', width: 12 }, { header: 'Second' }];
  sheet.addRow([1, 2]);
  const columns = [{ name: 'a' }, { name: 'b' }];
  const table = sheet.addTable({ name: 'Kept', ref: 'A5', columns, rows: [[1, 2]] });
  const before = JSON.stringify(sheet.model);
  const row = [3, longTip(256)];
  for (const edit of [
    () =>
      sheet.addTable({
        name: 'New',
        ref: 'D1',
        columns,
        rows: [[1, 2], row],
      }),
    () => (sheet.columns = [{ header: 'q' }, { header: longTip(256) }]),
    () => (sheet.columns = [{ header: ['q', longTip(256)] }]),
    () => (sheet.getColumn(1).header = ['q', longTip(256)]),
    () => {
      table.addRow(row);
      table.commit();
    },
  ])
    assert.throws(edit, /tooltip.*255/);
  assert.equal(JSON.stringify(sheet.model), before);
  assert.equal(sheet.getColumn('first').width, 12);
  assert.equal(sheet.getTable('New'), undefined);
});
