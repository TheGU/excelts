import { storedRow } from './sparse-handles.mjs';
import assert from 'node:assert/strict';
import test from 'node:test';
import {
  accountingBytes,
  accountingIds,
  exportedNumberFormats,
  isLocaleDate,
  localeBytes,
  localeIds,
  serialDate,
} from './accounting-fixture.mjs';
import { ModelContainer, ValueType, Workbook, stream } from '@thegu/excelts';
import { Readable } from 'node:stream';
import { strFromU8, strToU8, zipSync, unzipSync } from 'fflate';

async function parts(book) {
  const archive = unzipSync(await book.xlsx.writeBuffer());
  return Object.fromEntries(
    Object.entries(archive).map(([name, bytes]) => [name, strFromU8(bytes)]),
  );
}

test('empty number formats stay editable and override a previous code until XLSX reload', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const cell = sheet.getCell('A1');
  cell.value = 45000;
  cell.numFmt = 'mm-dd-yy';
  cell.numFmt = '';
  assert.equal(cell.numFmt, '');
  assert.equal(cell.model.style.numFmt, '');
  for (const invalid of [true, {}, '0'.repeat(256), '\ud800']) {
    assert.throws(() => {
      cell.numFmt = invalid;
    });
    assert.equal(cell.numFmt, '');
  }
  const shared = { numFmt: '0.00', font: { bold: true } };
  sheet.getCell('B1').value = 10;
  sheet.getCell('C1').value = 11;
  sheet.getCell('B1').style = sheet.getCell('C1').style = shared;
  shared.numFmt = '';
  const copy = new Workbook();
  copy.model = book.model;
  const tab = copy.getWorksheet();
  assert.equal(tab.getCell('A1').numFmt, '');
  assert.equal(tab.getCell('B1').numFmt, '');
  tab.getCell('B1').style.numFmt = '0%';
  assert.equal(tab.getCell('C1').numFmt, '0%');
  assert.equal(shared.numFmt, '');
  const bytes = await book.xlsx.writeBuffer();
  assert.doesNotMatch(strFromU8(unzipSync(bytes)['xl/styles.xml']), /formatCode=""/);
  const loaded = (await new Workbook().xlsx.load(bytes)).getWorksheet();
  assert.equal(loaded.getCell('A1').value, 45000);
  assert.equal(loaded.getCell('A1').numFmt, undefined);
  assert.equal(loaded.getCell('B1').numFmt, undefined);
  assert.equal(loaded.getCell('C1').font.bold, true);
});

test('cleared axis formats update allocated cells but new cells inherit only nonempty codes', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet();
  const col = sheet.getColumn(1);
  col.numFmt = '0.00';
  const row = sheet.getRow(2);
  row.font = { italic: true };
  row.numFmt = 'mm-dd-yy';
  sheet.getCell('C2').value = 45000;
  row.numFmt = '';
  assert.equal(sheet.getCell('C2').numFmt, '');
  assert.equal(row.numFmt, '');
  assert.equal(sheet.getCell('A2').numFmt, '0.00');
  assert.equal(sheet.getCell('A2').font.italic, true);
  assert.equal(sheet.getCell('B2').numFmt, undefined);
  sheet.getColumn(2).numFmt = '';
  assert.equal(sheet.getCell('B2').numFmt, '');
  assert.equal(sheet.getCell('B3').numFmt, undefined);
  assert.equal(sheet.getColumn(2).isDefault, true);
  sheet.getRow(4).numFmt = '';
  assert.equal(sheet.getCell('D4').numFmt, undefined);
  sheet.getCell('A2').value = 10;
  const again = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  assert.equal(again.getCell('A2').numFmt, '0.00');
  assert.equal(again.getCell('C2').numFmt, undefined);
  assert.equal(again.getCell('C2').value, 45000);
});

test('empty date formats use the built-in date style for direct and cached dates', async () => {
  const stamp = new Date('2025-01-02Z');
  for (const date1904 of [false, true]) {
    const book = new Workbook();
    book.properties.date1904 = date1904;
    const sheet = book.addWorksheet();
    sheet.getCell('A1').value = stamp;
    sheet.getCell('B1').value = { formula: 'A1', result: stamp };
    for (const address of ['A1', 'B1']) sheet.getCell(address).style = { numFmt: '' };
    const loaded = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
    assert.deepEqual(loaded.getCell('A1').value, stamp);
    assert.deepEqual(loaded.getCell('B1').result, stamp);
    for (const address of ['A1', 'B1']) assert.equal(loaded.getCell(address).numFmt, 'mm-dd-yy');
  }
});

test('an empty number format supersedes a retained regional ID on edit or model import', async () => {
  const book = await new Workbook().xlsx.load(await localeBytes({ Workbook }, false, [27]));
  const sheet = book.getWorksheet();
  const cell = sheet.getCell('A1');
  assert.equal(cell.model.style.numFmtId, 27);
  cell.style.numFmt = '';
  assert.equal(cell.model.style.numFmtId, undefined);
  const other = sheet.getCell('B1');
  const model = other.model;
  model.style.numFmt = '';
  other.model = model;
  assert.equal(other.numFmt, '');
  assert.equal(other.model.style.numFmtId, undefined);
  const again = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  // The value is a date, which takes the date format when it has none of its own.
  assert.equal(again.getCell('A1').numFmt, 'mm-dd-yy');
  assert.deepEqual(again.getCell('A1').value, serialDate(45292.5));
  assert.deepEqual(again.getCell('B1').result, serialDate(0.5));
});

async function unstyledNumbers(date1904, axis, zero) {
  const book = new Workbook();
  book.properties.date1904 = date1904;
  const sheet = book.addWorksheet('Data');
  const defaults = axis === 'row' ? sheet.getRow(1) : sheet.getColumn(1);
  defaults.font = { bold: true };
  defaults.numFmt = 'mm-dd-yy';
  const refs = axis === 'row' ? ['A1', 'B1', 'C1', 'D1'] : ['A1', 'A2', 'A3', 'A4'];
  sheet.getCell(refs[0]).value = 45000;
  sheet.getCell(refs[1]).value = { formula: 'A1', result: 45000 };
  sheet.getCell(refs[2]).value = 45000;
  const archive = unzipSync(await book.xlsx.writeBuffer());
  const path = 'xl/worksheets/sheet1.xml';
  let xml = strFromU8(archive[path]);
  for (const address of refs.slice(0, 2)) {
    const cell = new RegExp('(<c r="' + address + '") s="[0-9]+"');
    assert.match(xml, cell);
    xml = xml.replace(cell, zero ? '$1 s="0"' : '$1');
  }
  archive[path] = strToU8(xml);
  return { bytes: zipSync(archive), refs };
}

test('stored numbers and formula caches ignore row and column defaults without a cell format', async () => {
  for (const date1904 of [false, true])
    for (const axis of ['row', 'column'])
      for (const zero of [false, true]) {
        const { bytes, refs } = await unstyledNumbers(date1904, axis, zero);
        const copy = await new Workbook().xlsx.load(bytes);
        for (const book of [copy, await new Workbook().xlsx.load(await copy.xlsx.writeBuffer())]) {
          const sheet = book.getWorksheet();
          const [number, formula, date, added] = refs.map((ref) => sheet.getCell(ref));
          assert.equal(number.value, 45000);
          assert.deepEqual(formula.value, { formula: 'A1', result: 45000 });
          for (const cell of [number, formula]) {
            assert.equal(cell.numFmt, undefined);
            assert.equal(cell.font?.bold, undefined);
          }
          assert.deepEqual(date.value, new Date(date1904 ? '2027-03-16Z' : '2023-03-15Z'));
          assert.equal(date.font.bold, true);
          assert.equal(added.numFmt, 'mm-dd-yy');
          assert.equal(added.font.bold, true);
          added.font.bold = false;
          assert.equal(number.font?.bold, undefined);
        }
      }
});

test('skipping column defaults still reads explicit cell styles and numeric values', async () => {
  const { bytes } = await unstyledNumbers(false, 'column', false);
  const sheet = (await new Workbook().xlsx.load(bytes, { ignoreNodes: ['cols'] })).getWorksheet();
  assert.equal(sheet.getCell('A1').value, 45000);
  assert.equal(sheet.getCell('A2').result, 45000);
  assert.deepEqual(sheet.getCell('A3').value, new Date('2023-03-15Z'));
  assert.equal(sheet.getCell('A4').numFmt, undefined);
});

test('cached stream styles apply row defaults to numbers and preserve unstyled formula caches', async () => {
  for (const styles of ['cache', 'ignore'])
    for (const zero of [false, true]) {
      const { bytes } = await unstyledNumbers(false, 'row', zero);
      const reader = new stream.xlsx.WorkbookReader(Readable.from([bytes]), { styles });
      let count = 0;
      for await (const sheet of reader)
        for await (const row of sheet) {
          assert.deepEqual(
            row.getCell(1).value,
            styles === 'cache' ? new Date('2023-03-15Z') : 45000,
          );
          assert.equal(row.getCell(2).result, 45000);
          assert.equal(row.getCell(1).font?.bold, styles === 'cache' ? true : undefined);
          assert.deepEqual(
            row.getCell(3).value,
            styles === 'cache' ? new Date('2023-03-15Z') : 45000,
          );
          count++;
        }
      assert.equal(count, 1);
    }
});

test('an empty merge follower without a style retains the column default', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  sheet.getColumn(2).numFmt = '0.000';
  sheet.mergeCells('A1:B1');
  sheet.getCell('A1').value = 'Heading';
  const files = unzipSync(await book.xlsx.writeBuffer());
  const path = 'xl/worksheets/sheet1.xml';
  const xml = strFromU8(files[path]);
  for (const style of ['', ' s="0"']) {
    files[path] = strToU8(xml.replace('</row>', '<c r="B1"' + style + '/></row>'));
    const copy = (await new Workbook().xlsx.load(zipSync(files))).getWorksheet();
    assert.equal(copy.getCell('B1').value, 'Heading');
    assert.equal(copy.getCell('B1').numFmt, '0.000');
    copy.unMergeCells('B1');
    assert.equal(copy.getCell('B1').numFmt, '0.000');
  }
});

test('an unstyled existing cell stays independent of a formatted column after a merge reload', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  sheet.getColumn(1).numFmt = 'mm-dd-yy';
  sheet.getCell('A1').value = 45000;
  sheet.getCell('A1').style = {};
  sheet.mergeCells('A1:B1');
  const copy = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  assert.equal(copy.getCell('A1').value, 45000);
  assert.equal(copy.getCell('B1').value, 45000);
  assert.equal(copy.getCell('B1').master, copy.getCell('A1'));
  assert.equal(copy.getCell('A2').numFmt, 'mm-dd-yy');
});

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

test('explicitly cloned styles stay independent and share equal XML records', async () => {
  const book = new Workbook();
  const s = book.addWorksheet();
  const style = {
    font: { name: 'A&B', color: { argb: 'FF123456' }, bold: true },
    alignment: { horizontal: 'center', vertical: 'middle', wrapText: true },
    fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEDCBA0' } },
  };
  const a = s.getCell('A1'),
    b = s.getCell('B1');
  a.style = structuredClone(style);
  b.style = { ...style, font: { bold: true, color: { argb: 'FF123456' }, name: 'A&B' } };
  style.font.color.argb = '00000000';
  assert.equal(a.font.color.argb, 'FF123456');
  a.style.font.bold = false;
  assert.equal(a.font.bold, false);
  assert.equal(b.font.bold, true);
  a.font.bold = true;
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
    a.border = { top: { style: 'wrong' } };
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
  assert.equal(a.font.size, 20);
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

test('editing row and column style defaults affects new cells and keeps prior cells independent', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Defaults');
  const prior = sheet.getCell('B2');
  prior.value = 'old';
  const column = sheet.getColumn('B');
  const row = sheet.getRow(2);
  const horizontal = row.style;
  const vertical = column.style;
  vertical.numFmt = '0.00';
  vertical.font = { name: 'Column' };
  horizontal.font = { name: 'Row' };
  horizontal.alignment = { horizontal: 'right' };
  assert.equal(prior.numFmt, undefined);
  assert.equal(prior.font, undefined);
  assert.equal(column.defn.style, vertical);
  sheet.getCell('C2').value = 'new';
  sheet.getCell('B3').value = 5;
  assert.equal(sheet.getCell('C2').font.name, 'Row');
  assert.equal(sheet.getCell('B3').font.name, 'Column');
  assert.equal(sheet.getCell('B3').numFmt, '0.00');
  row.font = { bold: true };
  column.numFmt = '0.000';
  assert.equal(column.style, vertical);
  assert.equal(row.style, horizontal);
  assert.equal(horizontal.font.bold, true);
  assert.equal(vertical.numFmt, '0.000');
  assert.equal(prior.font.bold, true);
  assert.equal(prior.numFmt, '0.000');
  const copy = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  assert.equal(copy.getRow(2).font.bold, true);
  assert.equal(copy.getColumn(2).numFmt, '0.000');
  assert.equal(copy.getCell('C2').alignment.horizontal, 'right');
  assert.equal(copy.getCell('B3').font.name, 'Column');
});

test('invalid axis style edits leave existing handles unchanged and replacement detaches them', () => {
  const sheet = new Workbook().addWorksheet();
  for (const axis of [sheet.getRow(4), sheet.getColumn('D')]) {
    const view = axis.style;
    view.protection = { locked: false };
    const saved = view.protection;
    assert.throws(() => {
      view.font = { size: -1 };
    }, RangeError);
    assert.throws(() => {
      axis.alignment = { indent: 300 };
    }, RangeError);
    assert.deepEqual(Object.keys(view), ['protection']);
    assert.equal(view.protection, saved);
    assert.equal(view, axis.style);
    axis.style = { font: { name: 'New' } };
    view.font = { name: 'Old' };
    assert.equal(axis.font.name, 'New');
    assert.equal(axis.protection, undefined);
  }
});

test('row defaults override shared column fields without losing other formats on new or copied rows', () => {
  const sheet = new Workbook().addWorksheet();
  const column = sheet.getColumn('C');
  column.style.numFmt = '0.00%';
  column.style.font = { name: 'Column' };
  const row = sheet.getRow(5);
  row.style.font = { name: 'Row' };
  row.values = [1, 2, 3];
  const copy = sheet.insertRow(6, [4, 5, 6], 'i');
  row.style.font = { name: 'New' };
  assert.equal(copy.style.font.name, 'Row');
  assert.equal(copy.getCell('C').numFmt, '0.00%');
  assert.equal(copy.getCell('C').font.name, 'Row');
  assert.equal(row.getCell('C').font.name, 'Row');
  assert.equal(row.getCell('D').font.name, 'New');
  assert.equal(sheet.getCell('C7').font.name, 'Column');
});

test('font records preserve omitted properties without losing the workbook default', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  sheet.getCell('A1').font = { vertAlign: 'superscript' };
  sheet.getCell('A2').font = { name: 'Arial Black', italic: true };
  const xml = (await parts(book))['xl/styles.xml'];
  const fonts = [...xml.matchAll(/<font>(.*?)<\/font>/g)].map((match) => match[1]);
  assert.match(fonts[0], /<name val="Calibri"/);
  assert.match(fonts[0], /<sz val="11"/);
  assert.equal(fonts[1], '<vertAlign val="superscript"/>');
  assert.doesNotMatch(fonts[2], /<sz /);
  const copy = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  assert.deepEqual(copy.getCell('A1').font, { vertAlign: 'superscript' });
  assert.deepEqual(copy.getCell('A2').font, { name: 'Arial Black', italic: true });
});

test('column property edits skip empty rows and reach allocated blanks in populated rows', () => {
  const sheet = new Workbook().addWorksheet();
  const column = sheet.getColumn(2);
  column.style.numFmt = '0.00';
  const empty = sheet.getCell('B3');
  const populated = sheet.getCell('B4');
  sheet.getCell('A4').value = 1;
  column.numFmt = '0.000';
  assert.equal(empty.numFmt, '0.00');
  assert.equal(populated.numFmt, '0.000');
  assert.equal(sheet.getCell('B5').numFmt, '0.000');
  sheet.getRow(3).font = { bold: true };
  assert.equal(empty.font.bold, true);
  sheet.getCell('A3').value = 2;
  column.numFmt = '0%';
  assert.equal(empty.numFmt, '0%');
});

test('a shared font remains live until replacement and is copied into each model', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const first = sheet.getCell('A1'),
    second = sheet.getCell('B1');
  const font = { name: 'Arial', size: 12, color: { argb: 'FF010203' } };
  first.font = font;
  second.style.font = font;
  const model = first.model;
  font.size = 20;
  first.style.font.bold = true;
  second.font.color.argb = 'FF112233';
  assert.equal(first.font, font);
  assert.equal(second.font, font);
  assert.equal(model.style.font.size, 12);
  assert.equal(model.style.font.color.argb, 'FF010203');
  assert.equal(first.model.style.font.size, 20);
  sheet.mergeCells('B1:C1');
  assert.equal(sheet.getCell('C1').font, font);
  first.font = { size: 10 };
  font.size = 18;
  assert.equal(first.font.size, 10);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const loaded = copy.getWorksheet().getCell('B1');
  assert.equal(loaded.font.size, 18);
  assert.equal(loaded.font.bold, true);
  assert.equal(loaded.font.color.argb, 'FF112233');
  loaded.font.color.argb = 'FF998877';
  loaded.style.font.size = 19;
  const again = await new Workbook().xlsx.load(await copy.xlsx.writeBuffer());
  assert.equal(again.getWorksheet().getCell('B1').font.size, 19);
  assert.equal(again.getWorksheet().getCell('B1').font.color.argb, 'FF998877');
});
test('invalid font edits fail at snapshot boundaries and remain repairable', async () => {
  const book = new Workbook();
  const cell = book.addWorksheet().getCell('A1');
  const font = { size: 14, color: { argb: 'FF123456' } };
  cell.font = font;
  font.size = -1;
  assert.throws(() => cell.model, RangeError);
  await assert.rejects(book.xlsx.writeBuffer(), RangeError);
  cell.font.size = 14;
  font.color.argb = 'invalid';
  await assert.rejects(book.xlsx.writeBuffer(), RangeError);
  cell.font = { bold: true };
  assert.equal(cell.font.bold, true);
  await book.xlsx.writeBuffer();
});
test('axis fonts are shared with existing and later cells until directly replaced', () => {
  const sheet = new Workbook().addWorksheet();
  const a = sheet.getCell('A1');
  a.value = 1;
  const column = sheet.getColumn(1);
  const row = sheet.getRow(1);
  const font = { name: 'Column' };
  column.font = font;
  assert.equal(a.font, font);
  const later = sheet.getCell('A2');
  assert.equal(later.font, font);
  const other = { name: 'Row' };
  row.font = other;
  assert.equal(a.font, other);
  assert.equal(sheet.getCell('B1').font, other);
  other.bold = true;
  assert.equal(a.font.bold, true);
  assert.equal(later.font.bold, undefined);
});

test('assigning a whole style shares caller edits, property writes and replacements', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Report');
  const a = sheet.getCell('A1'),
    b = sheet.getCell('B1');
  const style = { font: { size: 12 }, alignment: { horizontal: 'left' } };
  a.style = style;
  b.style = style;
  assert.equal(a.style, style);
  assert.equal(b.style, style);
  style.font.size = 20;
  a.style.numFmt = '0.00';
  assert.equal(b.numFmt, '0.00');
  assert.equal(style.numFmt, '0.00');
  b.style.alignment = { horizontal: 'right' };
  assert.equal(a.alignment, style.alignment);
  // A setter changes one cell and leaves the shared object to the others.
  const c = sheet.getCell('C1');
  c.style = style;
  c.numFmt = '0%';
  c.alignment = { horizontal: 'center' };
  assert.equal(a.numFmt, '0.00');
  assert.equal(b.alignment.horizontal, 'right');
  assert.equal(style.alignment.horizontal, 'right');
  assert.equal(c.font, style.font);
  delete style.alignment;
  assert.equal(a.alignment, undefined);
  const model = book.model;
  const rowModel = sheet.getRow(1).model;
  a.style = { font: { size: 10 } };
  style.font.size = 22;
  assert.equal(a.font.size, 10);
  assert.equal(b.font.size, 22);
  assert.equal(rowModel.cells[1].style.font.size, 20);
  const previous = new Workbook();
  previous.model = model;
  assert.equal(previous.getWorksheet().getCell('B1').font.size, 20);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(copy.getWorksheet().getCell('B1').font.size, 22);
});
test('whole style assignment validates before replacing and at capture', async () => {
  const book = new Workbook();
  const c = book.addWorksheet().getCell('A1');
  c.value = 1;
  const style = { font: { bold: true } };
  c.style = style;
  assert.throws(() => {
    c.style = { alignment: { indent: 999 } };
  }, RangeError);
  assert.throws(() => {
    c.font = { size: -1 };
  }, RangeError);
  assert.equal(c.style, style);
  assert.equal(style.font.bold, true);
  style.alignment = { indent: 300 };
  assert.throws(() => c.model, RangeError);
  await assert.rejects(book.xlsx.writeBuffer(), RangeError);
  c.alignment = { indent: 3 };
  assert.equal(style.alignment.indent, 3);
  await book.xlsx.writeBuffer();
});

test('rows and columns share whole style inputs and keep inherited fields after replacement', () => {
  const sheet = new Workbook().addWorksheet();
  const row = sheet.getRow(2),
    column = sheet.getColumn('C');
  const common = { font: { size: 12 }, numFmt: '0%' };
  row.style = common;
  column.style = common;
  const cell = sheet.getCell('C2');
  assert.equal(row.style, common);
  assert.equal(column.style, common);
  assert.equal(cell.font, common.font);
  common.font.size = 18;
  assert.equal(cell.font.size, 18);
  row.style.numFmt = '0.00';
  assert.equal(column.numFmt, '0.00');
  assert.equal(common.numFmt, '0.00');
  row.numFmt = '0.000';
  assert.equal(row.numFmt, '0.000');
  assert.equal(row.font, common.font);
  assert.equal(column.numFmt, '0.00');
  assert.equal(common.numFmt, '0.00');
  row.style = { numFmt: '0' };
  assert.equal(column.style, common);
  assert.equal(cell.font.size, 18);
});

test('document imports share nondefault style indexes only within one load', async () => {
  const book = new Workbook();
  for (const name of ['One', 'Two']) {
    const sheet = book.addWorksheet(name);
    sheet.addRow([1, 2, 3, 4, 5]);
    for (const address of ['A1', 'B1'])
      sheet.getCell(address).style = { font: { size: 12 }, numFmt: '0.00' };
    sheet.getCell('C1').style = { font: { size: 12 }, numFmt: '0%' };
  }
  const bytes = await book.xlsx.writeBuffer();
  const loaded = await new Workbook().xlsx.load(bytes);
  const separate = await new Workbook().xlsx.load(bytes);
  const first = loaded.getWorksheet('One');
  const a = first.getCell('A1'),
    b = first.getCell('B1');
  const second = loaded.getWorksheet('Two').getCell('A1');
  assert.equal(a.style, b.style);
  assert.equal(a.style, second.style);
  assert.notEqual(a.style, first.getCell('C1').style);
  assert.notEqual(a.style, separate.getWorksheet('One').getCell('A1').style);
  assert.notEqual(first.getCell('D1').style, first.getCell('E1').style);
  a.style.font.size = 17;
  b.style.numFmt = '0.0000';
  assert.equal(second.font.size, 17);
  assert.equal(second.numFmt, '0.0000');
  b.numFmt = '0.00000';
  assert.equal(b.font, second.font);
  assert.equal(a.numFmt, '0.0000');
  assert.equal(second.numFmt, '0.0000');
  assert.equal(separate.getWorksheet('One').getCell('A1').font.size, 12);
  a.style = { font: { size: 8 } };
  const again = await new Workbook().xlsx.load(await loaded.xlsx.writeBuffer());
  assert.equal(again.getWorksheet('One').getCell('A1').font.size, 8);
  assert.equal(again.getWorksheet('Two').getCell('A1').font.size, 17);
});

test('merge shares the original style and whole replacements detach even for lazy followers', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet();
  const first = { font: { bold: true } };
  const master = sheet.getCell('A1');
  master.value = 7;
  master.style = first;
  sheet.mergeCells('A1:D1');
  const follower = sheet.getCell('B1');
  assert.equal(follower.style, first);
  master.style = { font: { italic: true } };
  assert.equal(sheet.getCell('D1').style, first);
  follower.numFmt = '0.00';
  assert.equal(sheet.getCell('C1').numFmt, '0.00');
  assert.equal(master.numFmt, undefined);
  follower.style = { font: { size: 14 } };
  assert.equal(master.font.italic, true);
  assert.equal(follower.value, 7);
  const copy = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  assert.equal(copy.getCell('A1').font.italic, true);
  assert.equal(copy.getCell('B1').font.size, 14);
  assert.equal(copy.getCell('C1').numFmt, '0.00');
  assert.equal(copy.getCell('D1').font.bold, true);
});

test('replacing a directly linked style leaves its value link intact through a model transfer', () => {
  const book = new Workbook(),
    sheet = book.addWorksheet();
  const master = sheet.getCell('A1'),
    follower = sheet.getCell('B1');
  master.value = 7;
  master.font = { bold: true };
  follower.merge(master);
  follower.style = { font: { italic: true } };
  assert.equal(master.font.bold, true);
  assert.equal(follower.value, 7);
  assert.equal(follower.model.directMerge, 'independent');
  const copy = new Workbook();
  copy.model = book.model;
  assert.equal(copy.getWorksheet().getCell('B1').font.italic, true);
  assert.equal(copy.getWorksheet().getCell('B1').value, 7);
});

async function componentWorkbook() {
  const book = new Workbook();
  const sheet = book.addWorksheet('Report');
  sheet.addRow([1, 2, 3]);
  const style = {
    font: { size: 12 },
    alignment: { horizontal: 'left' },
    protection: { locked: false, hidden: true },
    border: { left: { style: 'thin', color: { indexed: 2 } } },
    fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF123456' } },
  };
  for (const [address, numFmt] of [
    ['A1', '0.0'],
    ['B1', '0.00'],
    ['C1', '0%'],
  ]) {
    sheet.getCell(address).style = { ...structuredClone(style), numFmt };
  }
  return book.xlsx.writeBuffer();
}

test('shared imported components propagate to unobserved styles on re-export', async () => {
  const bytes = await componentWorkbook();
  const book = await new Workbook().xlsx.load(bytes);
  const a = book.getWorksheet().getCell('A1');
  a.font.size = 16;
  a.border.left.color.indexed = 8;
  a.fill.fgColor.argb = 'FF654321';
  a.alignment.horizontal = 'right';
  a.protection.hidden = false;
  // No access to either sibling until after the second export.
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const b = copy.getWorksheet().getCell('B1');
  assert.equal(b.font.size, 16);
  assert.equal(b.fill.fgColor.argb, 'FF654321');
  assert.equal(b.border.left.color.indexed, 8);
  assert.equal(b.alignment.horizontal, 'left');
  assert.equal(b.protection.hidden, true);
  assert.equal(b.numFmt, '0.00');
  const separate = await new Workbook().xlsx.load(bytes);
  assert.equal(separate.getWorksheet().getCell('B1').font.size, 12);
});

test('replacing or clearing a shared component affects only its format', async () => {
  const book = await new Workbook().xlsx.load(await componentWorkbook());
  const sheet = book.getWorksheet();
  const a = sheet.getCell('A1'),
    b = sheet.getCell('B1'),
    c = sheet.getCell('C1');
  assert.notEqual(a.style, b.style);
  for (const key of ['font', 'fill', 'border']) assert.equal(a[key], b[key]);
  for (const key of ['alignment', 'protection']) assert.notEqual(a[key], b[key]);
  assert.throws(() => {
    b.font = { size: -5 };
  }, RangeError);
  assert.equal(b.font, a.font);
  b.font = { bold: true };
  b.fill = undefined;
  a.font.size = 14;
  a.fill.fgColor.argb = 'FF000000';
  assert.equal(c.font.size, 14);
  assert.equal(c.fill.fgColor.argb, 'FF000000');
  assert.deepEqual(b.font, { bold: true });
  assert.equal(b.fill, undefined);
  assert.equal(b.border, a.border);
  c.border.left.style = 'bad';
  assert.throws(() => b.model, RangeError);
  c.border.left.style = 'double';
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const again = copy.getWorksheet().getCell('B1');
  assert.deepEqual(again.font, { bold: true });
  assert.deepEqual(again.fill, { type: 'pattern', pattern: 'none' });
  assert.equal(again.border.left.style, 'double');
});

test('column setters override earlier defaults on populated rows even when the target is blank', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Report');
  const first = sheet.addRow(['Item']);
  first.font = { bold: true };
  first.numFmt = '0.0';
  first.alignment = { horizontal: 'right' };
  const empty = sheet.getRow(4);
  empty.font = { strike: true };
  const column = sheet.getColumn(3);
  const italic = { italic: true };
  column.font = italic;
  column.numFmt = '0.00';
  const blank = first.findCell(3);
  assert.ok(blank);
  assert.equal(blank.font, italic);
  assert.equal(blank.numFmt, '0.00');
  assert.equal(blank.alignment.horizontal, 'right');
  assert.equal(blank.value, null);
  assert.equal(first.cellCount, 3);
  assert.equal(first.actualCellCount, 1);
  assert.equal(empty.findCell(3), undefined);
  assert.equal(sheet.findRow(2), undefined);
  italic.underline = true;
  const xml = (await parts(book))['xl/worksheets/sheet1.xml'];
  assert.match(xml, /<c r="C1" s="\d+"/);
  const loaded = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  const saved = loaded.findCell(1, 3);
  assert.deepEqual(saved.font, { italic: true, underline: true });
  assert.equal(saved.numFmt, '0.00');
  assert.equal(saved.alignment.horizontal, 'right');
  assert.equal(saved.value, null);
});

test('column style fields and setters differ when applied before or after a row is populated', () => {
  const sheet = new Workbook().addWorksheet();
  const first = sheet.addRow(['A']);
  const second = sheet.getRow(2);
  first.numFmt = '0.000';
  second.numFmt = '0.000';
  const col = sheet.getColumn(3);
  col.style.numFmt = '0%';
  assert.equal(first.findCell(3), undefined);
  col.numFmt = '0.00%';
  assert.equal(first.findCell(3)?.numFmt, '0.00%');
  assert.equal(second.findCell(3), undefined);
  second.getCell(1).value = 'B';
  assert.equal(second.getCell(3).numFmt, '0.000');
  first.numFmt = '0.0';
  assert.equal(first.getCell(3).numFmt, '0.0');
  assert.equal(col.numFmt, '0.00%');
});

test('column setters visit stored rows without expanding merged spans or intervening gaps', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.getCell('A1').value = 'Top';
  sheet.mergeCells('A1:B1048575');
  sheet.getCell('B1048576').value = 'Tail';
  const column = sheet.getColumn(3);
  assert.throws(() => {
    column.font = { size: -1 };
  });
  assert.equal(sheet.findCell(1, 3), undefined);
  column.font = { bold: true };
  assert.equal(sheet.findCell(1, 3)?.font.bold, true);
  assert.equal(sheet.findCell(1048576, 3)?.font.bold, true);
  assert.equal(storedRow(sheet, 900000), undefined);
  assert.equal(sheet.allocatedRows().length, 2);
});

test('built-in scientific notation loads as numbers and unknown formats are ignored', async () => {
  const book = new Workbook();
  const cell = book.addWorksheet().getCell('A1');
  cell.value = 45292.5;
  cell.numFmt = '0.00E+00';
  const archive = unzipSync(await book.xlsx.writeBuffer());
  const xml = strFromU8(archive['xl/styles.xml']);
  function withId(id) {
    archive['xl/styles.xml'] = strToU8(xml.replace('numFmtId="11"', 'numFmtId="' + id + '"'));
    return zipSync(archive);
  }
  const copy = await new Workbook().xlsx.load(withId(48));
  const imported = copy.getWorksheet().getCell('A1');
  assert.equal(imported.numFmt, '##0.0E+0');
  assert.equal(imported.value, 45292.5);
  const unknown = (await new Workbook().xlsx.load(withId(163))).getWorksheet().getCell('A1');
  assert.equal(unknown.numFmt, undefined);
  assert.equal(unknown.value, 45292.5);
});

test('built-in negative, clock and scientific formats use standard IDs before custom formats', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const formats = [
    [22, 'm/d/yy "h":mm'],
    [37, '#,##0 ;(#,##0)'],
    [38, '#,##0 ;[Red](#,##0)'],
    [39, '#,##0.00 ;(#,##0.00)'],
    [40, '#,##0.00 ;[Red](#,##0.00)'],
    [45, 'mm:ss'],
    [46, '[h]:mm:ss'],
    [47, 'mmss.0'],
    [48, '##0.0E+0'],
    [164, 'm/d/yy h:mm'],
    [165, '#,##0.00;(#,##0.00)'],
    [164, 'm/d/yy h:mm'],
  ];
  for (const [, format] of formats) {
    const cell = sheet.addRow([45292.5]).getCell(1);
    cell.numFmt = format;
  }
  const archive = await parts(book);
  const xml = archive['xl/styles.xml'];
  assert.match(xml, /<numFmts count="2">/);
  const xfs = Array.from(
    xml.match(/<cellXfs\b.*?<\/cellXfs>/)[0].matchAll(/numFmtId="(\d+)"/g),
    (m) => Number(m[1]),
  );
  const indices = Array.from(
    archive['xl/worksheets/sheet1.xml'].matchAll(/<c r="A\d+" s="(\d+)"/g),
    (m) => Number(m[1]),
  );
  assert.deepEqual(
    indices.map((index) => xfs[index]),
    formats.map(([id]) => id),
  );
  const loaded = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  for (const [i, [, format]] of formats.entries())
    assert.equal(loaded.getWorksheet().getCell(i + 1, 1).numFmt, format);
});

test('inherited scientific formatting survives a streaming writer and cached style reader', async () => {
  const writer = new stream.xlsx.WorkbookWriter({ useStyles: true });
  const sheet = writer.addWorksheet('Scientific');
  sheet.getColumn(1).numFmt = '##0.0E+0';
  sheet.addRow([45292.5]).commit();
  await writer.commit();
  const bytes = writer.stream.read();
  const xml = strFromU8(unzipSync(new Uint8Array(bytes))['xl/styles.xml']);
  assert.match(xml, /numFmtId="48"/);
  assert.doesNotMatch(xml, /<numFmts/);
  const rows = [];
  const reader = new stream.xlsx.WorkbookReader(Readable.from([bytes]), { styles: 'cache' });
  for await (const tab of reader)
    for await (const row of tab) rows.push([row.getCell(1).numFmt, row.getCell(1).value]);
  assert.deepEqual(rows, [['##0.0E+0', 45292.5]]);
});

async function accountingWorkbook(date1904 = false) {
  const bytes = await accountingBytes({ Workbook }, date1904, (sheet) => {
    sheet.getCell('B9').numFmt = sheet.getCell('A1').numFmt;
    sheet.getColumn(5).numFmt = sheet.getCell('A3').numFmt;
    sheet.getRow(10).numFmt = sheet.getCell('A2').numFmt;
    sheet.getColumn(6).numFmt = '0%';
    sheet.getRow(11).font = { italic: true };
  });
  return new Workbook().xlsx.load(bytes);
}

test('accounting IDs stay attached to styled numbers and blank cells through repeated saves', async () => {
  for (const calendar of [false, true]) {
    let book = await accountingWorkbook(calendar);
    for (let pass = 0; pass < 2; pass++) {
      const sheet = book.getWorksheet();
      assert.equal(book.properties.date1904 ?? false, calendar);
      for (const i of accountingIds.keys()) {
        const cell = sheet.getCell(i + 1, 1);
        assert.equal(cell.numFmt, undefined);
        assert.equal(cell.value, -1234.56);
        assert.deepEqual(Object.keys(cell.style), ['font', 'fill', 'border']);
      }
      assert.equal(sheet.getCell('B9').value, null);
      const { cells } = exportedNumberFormats(await book.xlsx.writeBuffer());
      assert.deepEqual(
        accountingIds.map((_, i) => cells.get('A' + (i + 1))),
        accountingIds,
      );
      assert.equal(cells.get('B9'), 5);
      book = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
    }
  }
});

test('accounting IDs survive unrelated edits but explicit formats and clears take precedence', async () => {
  const book = await accountingWorkbook();
  const sheet = book.getWorksheet();
  sheet.getCell('A1').font = { bold: true };
  sheet.getCell('A1').font.italic = true;
  sheet.getCell('A2').style.alignment = { horizontal: 'right' };
  sheet.getCell('A3').numFmt = '0.00%';
  sheet.getCell('A4').style.numFmt = undefined;
  sheet.getCell('A5').style = { font: { bold: true } };
  sheet.getCell('A6').numFmt = '0.000"x"';
  const { cells } = exportedNumberFormats(await book.xlsx.writeBuffer());
  assert.deepEqual(
    accountingIds.map((_, i) => cells.get('A' + (i + 1))),
    [5, 6, 10, 0, 0, 164, 43, 44],
  );
  const loaded = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(loaded.getWorksheet().getCell('A1').font.italic, true);
  assert.equal(loaded.getWorksheet().getCell('A6').numFmt, '0.000"x"');
});

test('accounting column defaults and row priority survive import and new cell creation', async () => {
  const book = await accountingWorkbook();
  const sheet = book.getWorksheet();
  const col = sheet.getColumn(5);
  assert.equal(col.isDefault, false);
  assert.equal(col.equivalentTo(sheet.getColumn(4)), false);
  for (const address of ['E10', 'E11', 'F10', 'F11']) sheet.getCell(address).value = 42;
  const { cells, xml, ids } = exportedNumberFormats(await book.xlsx.writeBuffer());
  assert.deepEqual(
    ['E10', 'E11', 'F10', 'F11'].map((key) => cells.get(key)),
    [6, 7, 6, 9],
  );
  assert.equal(ids[Number(xml.match(/<col min="5"[^>]* style="(\d+)"/)[1])], 7);
});

test('merging applies the master format to an accounting follower and without style keeps it', async () => {
  const book = await accountingWorkbook();
  const sheet = book.getWorksheet();
  sheet.mergeCellsWithoutStyle('A9:B9');
  sheet.getCell('E12');
  sheet.mergeCells('D12:E12');
  sheet.unMergeCells('E12');
  const { cells } = exportedNumberFormats(await book.xlsx.writeBuffer());
  assert.equal(cells.get('B9'), 5);
  assert.equal(cells.get('E12'), 7);
});

test('a table column style patch only replaces accounting when it specifies a format', async () => {
  const book = await accountingWorkbook();
  const sheet = book.getWorksheet();
  const table = sheet.addTable({
    name: 'Amounts',
    ref: 'A1',
    columns: [{ name: 'Amount', style: { font: { italic: true } } }],
    rows: [[5], [6]],
  });
  const formats = async () => exportedNumberFormats(await book.xlsx.writeBuffer()).cells;
  assert.equal((await formats()).get('A2'), 6);
  table.getColumn(0).style = { numFmt: '0.00' };
  table.commit();
  assert.equal((await formats()).get('A2'), 2);
});

test('East Asian built-in formats load as dates in both readers and keep their IDs', async () => {
  for (const calendar of [false, true]) {
    const bytes = await localeBytes({ Workbook }, calendar);
    const date = serialDate(45292.5, calendar);
    const time = serialDate(0.5, calendar);
    const check = (row, id) => {
      const [a, b, c] = [1, 2, 3].map((col) => row.getCell(col));
      assert.deepEqual(a.value, isLocaleDate(id) ? date : 45292.5, 'ID ' + id);
      assert.deepEqual(b.result, isLocaleDate(id) ? time : 0.5, 'ID ' + id);
      assert.equal(a.type, isLocaleDate(id) ? ValueType.Date : ValueType.Number);
      assert.equal(a.numFmt, undefined);
      assert.equal(c.value, 45292.5);
    };
    const book = await new Workbook().xlsx.load(bytes);
    for (const [i, id] of localeIds.entries()) check(book.getWorksheet().getRow(i + 1), id);
    for (const styles of ['cache', 'ignore']) {
      const reader = new stream.xlsx.WorkbookReader(Readable.from([bytes]), { styles });
      for await (const sheet of reader)
        for await (const row of sheet)
          check(row, styles === 'cache' ? localeIds[row.number - 1] : 0);
    }
    // A new date keeps the format of its cell. It does not become mm-dd-yy.
    book.getWorksheet().getCell('A1').value = new Date(0);
    const { cells } = exportedNumberFormats(await book.xlsx.writeBuffer());
    for (const [i, id] of localeIds.entries())
      assert.deepEqual([cells.get('A' + (i + 1)), cells.get('B' + (i + 1))], [id, id]);
  }
});

test('a file that spells out an East Asian format decides whether it is a date', async () => {
  for (const [code, expected] of [
    ['0.00', 45292.5],
    ['yyyy-mm-dd', serialDate(45292.5)],
  ]) {
    const files = unzipSync(await localeBytes({ Workbook }, false, [31]));
    const part = 'xl/styles.xml';
    files[part] = strToU8(
      strFromU8(files[part]).replace(
        '<fonts',
        `<numFmts count="1"><numFmt numFmtId="31" formatCode="${code}"/></numFmts><fonts`,
      ),
    );
    const cell = (await new Workbook().xlsx.load(zipSync(files))).getWorksheet().getCell('A1');
    assert.equal(cell.numFmt, code);
    assert.deepEqual(cell.value, expected);
  }
});

test('locale-specific built-ins retain values and formula caches in either calendar', async () => {
  for (const calendar of [false, true]) {
    const book = await new Workbook().xlsx.load(await localeBytes({ Workbook }, calendar));
    const sheet = book.getWorksheet();
    assert.equal(sheet.rowCount, localeIds.length);
    for (const i of localeIds.keys()) {
      const row = sheet.getRow(i + 1);
      assert.equal(row.getCell(1).numFmt, undefined);
      assert.equal(row.getCell(2).numFmt, undefined);
      assert.equal(row.getCell(3).value, 45292.5);
    }
    sheet.getCell('A1').alignment = { horizontal: 'right' };
    sheet.getCell('A1').value = 1234;
    sheet.getCell('A2').numFmt = '0.00%';
    sheet.getCell('A3').numFmt = undefined;
    const bytes = await book.xlsx.writeBuffer();
    const { cells } = exportedNumberFormats(bytes);
    assert.equal(cells.get('A1'), 27);
    assert.equal(cells.get('B1'), 27);
    assert.equal(cells.get('A2'), 10);
    assert.equal(cells.get('B2'), 28);
    // A date without a format of its own takes mm-dd-yy.
    assert.equal(cells.get('A3'), 14);
    assert.equal(cells.get('B3'), 29);
    const loaded = await new Workbook().xlsx.load(bytes);
    assert.equal(loaded.properties.date1904 ?? false, calendar);
    assert.deepEqual(loaded.getWorksheet().getCell('A1').value, serialDate(1234, calendar));
    assert.deepEqual(loaded.getWorksheet().getCell('B1').result, serialDate(0.5, calendar));
  }
});

test('unassigned built-in gaps and missing custom records leave the value unformatted', async () => {
  for (const id of [23, 26, 63, 66, 71, 80, 82, 163, 164, 199]) {
    const bytes = await localeBytes({ Workbook }, false, [id]);
    const cell = (await new Workbook().xlsx.load(bytes)).getWorksheet().getCell('A1');
    assert.equal(cell.numFmt, undefined, 'ID ' + id);
    assert.equal(cell.value, 45292.5);
  }
});

test('custom formats decode OOXML escapes once through repeated XLSX saves', async () => {
  const formats = [
    '0"_x0041_"',
    '0"_x005F_x0041_"',
    '0"\u0001\t\r\n"',
    '0"_x000D_\\x & <"',
    '0"' + '_x0041_'.repeat(36) + '"',
  ];
  assert.equal(formats.at(-1).length, 255);
  let book = new Workbook();
  const sheet = book.addWorksheet();
  for (const format of formats) sheet.addRow([42]).getCell(1).numFmt = format;
  for (let pass = 0; pass < 4; pass++) {
    const bytes = await book.xlsx.writeBuffer();
    book = await new Workbook().xlsx.load(bytes);
    const cells = book
      .getWorksheet()
      .getRows(1, formats.length)
      .map((row) => row.getCell(1));
    assert.deepEqual(
      cells.map((cell) => cell.numFmt),
      formats,
    );
    assert.ok(cells.every((cell) => cell.value === 42));
  }
});

test('ordinary and conditional formats decode the same escaped characters', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const format = '0"_x0041_ & <"';
  sheet.getCell('A1').value = 1;
  sheet.getCell('A1').numFmt = format;
  sheet.addConditionalFormatting({
    ref: 'A1',
    rules: [{ type: 'expression', formulae: ['A1>0'], style: { numFmt: format } }],
  });
  const bytes = await book.xlsx.writeBuffer();
  const copy = (await new Workbook().xlsx.load(bytes)).getWorksheet();
  assert.equal(copy.conditionalFormattings[0].rules[0].style.numFmt.formatCode, format);
  assert.equal(copy.getCell('A1').numFmt, format);
});

test('plain model containers retain imported formats across load, model edits and export', async () => {
  const container = await new ModelContainer().xlsx.load(await accountingBytes({ Workbook }));
  const first = container.model.worksheets[0].rows[0].cells[0];
  assert.equal(first.style.numFmtId, 5);
  first.style.font = { bold: true };
  const copy = new ModelContainer(structuredClone(container.model));
  const bytes = await copy.xlsx.writeBuffer();
  const { cells } = exportedNumberFormats(bytes);
  assert.deepEqual(
    accountingIds.map((_, i) => cells.get('A' + (i + 1))),
    accountingIds,
  );
  const loaded = await new Workbook().xlsx.load(bytes);
  assert.equal(loaded.getWorksheet().getCell('A1').font.bold, true);
});

test('workbook and worksheet copies preserve regional numbers and formula caches across both calendars', async () => {
  for (const calendar of [false, true]) {
    const source = await new Workbook().xlsx.load(await localeBytes({ Workbook }, calendar));
    const book = new Workbook();
    book.model = structuredClone(source.model);
    for (const transfer of ['workbook', 'worksheet']) {
      const sheet = book.getWorksheet();
      if (transfer === 'worksheet') sheet.model = structuredClone(sheet.model);
      assert.equal(book.properties.date1904 ?? false, calendar);
      const { cells } = exportedNumberFormats(await book.xlsx.writeBuffer());
      for (const [i, id] of localeIds.entries()) {
        const row = sheet.getRow(i + 1);
        const [value, result] = [45292.5, 0.5].map((serial) =>
          isLocaleDate(id) ? serialDate(serial, calendar) : serial,
        );
        assert.deepEqual(row.getCell(1).value, value);
        assert.deepEqual(row.getCell(2).result, result);
        assert.equal(row.getCell(2).formula, 'A' + (i + 1));
        assert.equal(row.getCell(1).numFmt, undefined);
        assert.equal(cells.get('A' + (i + 1)), id, transfer);
        assert.equal(cells.get('B' + (i + 1)), id, transfer);
        assert.equal(cells.get('C' + (i + 1)), 0);
      }
    }
  }
});

test('model copies keep accounting IDs on blank cells and row and column defaults', async () => {
  const book = await accountingWorkbook();
  const sheet = book.getWorksheet();
  const model = JSON.parse(JSON.stringify(sheet.model));
  sheet.model = model;
  for (const address of ['E10', 'E11', 'F10', 'F11']) sheet.getCell(address).value = 1;
  const { cells, xml, ids } = exportedNumberFormats(await book.xlsx.writeBuffer());
  assert.deepEqual(
    accountingIds.map((_, i) => cells.get('A' + (i + 1))),
    accountingIds,
  );
  assert.equal(cells.get('B9'), 5);
  assert.deepEqual(
    ['E10', 'E11', 'F10', 'F11'].map((key) => cells.get(key)),
    [6, 7, 6, 9],
  );
  assert.equal(ids[Number(xml.match(/<col min="5"[^>]* style="(\d+)"/)[1])], 7);
  assert.equal(sheet.getRow(10).model.style.numFmtId, 6);
  assert.equal(sheet.getColumn(5).numFmt, undefined);
});

test('individual row and cell model copies retain accounting unless a format is supplied or cleared', async () => {
  const book = await accountingWorkbook();
  const sheet = book.getWorksheet();
  const row = sheet.getRow(1);
  row.model = structuredClone(row.model);
  const cell = sheet.getCell('A2');
  const model = structuredClone(cell.model);
  model.style.font = { italic: true };
  cell.model = model;
  model.style.font.italic = false;
  assert.equal(cell.font.italic, true);
  assert.deepEqual(Object.keys(cell.style), ['font', 'fill', 'border']);
  assert.equal(cell.numFmt, undefined);
  const changed = sheet.getCell('A3').model;
  changed.style.numFmt = '0.00%';
  sheet.getCell('A3').model = changed;
  const cleared = sheet.getCell('A4').model;
  cleared.style.numFmt = undefined;
  sheet.getCell('A4').model = cleared;
  const deleted = sheet.getCell('A5').model;
  delete deleted.style.numFmtId;
  sheet.getCell('A5').model = deleted;
  const { cells } = exportedNumberFormats(await book.xlsx.writeBuffer());
  assert.deepEqual(
    accountingIds.map((_, i) => cells.get('A' + (i + 1))),
    [5, 6, 10, 0, 0, 42, 43, 44],
  );
  assert.equal(cell.model.style.numFmtId, 6);
  assert.equal(Object.hasOwn(sheet.getCell('A3').model.style, 'numFmtId'), false);
  cell.numFmt = undefined;
  assert.deepEqual(cell.model.style, {
    font: { italic: true },
    fill: { type: 'pattern', pattern: 'none' },
    border: {},
  });
});

test('model assignments reject unsupported format IDs before updating cells, rows, columns or sheets', async () => {
  const book = await accountingWorkbook();
  const sheet = book.getWorksheet();
  const original = sheet.getCell('A1');
  for (const bad of [0, 4, 5.5, 14, 82, 164, NaN, Infinity, '5', null]) {
    const model = original.model;
    model.value = 99;
    model.style.numFmtId = bad;
    assert.throws(() => {
      original.model = model;
    }, /format id/i);
    assert.equal(original.value, -1234.56);
  }
  const row = sheet.getRow(1);
  const next = row.model;
  next.style.numFmtId = 164;
  next.height = 50;
  assert.throws(() => {
    row.model = next;
  }, /format id/i);
  assert.equal(row.height, undefined);
  const tab = sheet.model;
  tab.cols[4].style.numFmtId = -1;
  assert.throws(() => {
    sheet.model = tab;
  }, /format id/i);
  const snapshot = book.model;
  snapshot.worksheets[0].rows[1].cells[0].style.numFmtId = 4;
  assert.throws(() => {
    book.model = snapshot;
  }, /format id/i);
  assert.equal(book.getWorksheet(), sheet);
  assert.equal(sheet.getCell('A1'), original);
  assert.equal(exportedNumberFormats(await book.xlsx.writeBuffer()).cells.get('A1'), 5);
});

function sharedModelSource() {
  const book = new Workbook();
  const first = book.addWorksheet('First');
  const second = book.addWorksheet('Second');
  const shared = { font: { bold: true }, numFmt: '0%' };
  for (const cell of [
    first.getCell('A1'),
    first.getCell('B1'),
    first.getCell('A2'),
    second.getCell('A1'),
  ]) {
    cell.value = 1;
    cell.style = shared;
  }
  first.getCell('C1').value = 1;
  first.getCell('C1').style = structuredClone(shared);
  return book;
}

test('model captures preserve shared whole styles inside each snapshot without leaking live edits', () => {
  const book = sharedModelSource();
  const sheet = book.getWorksheet('First');
  const a = sheet.getCell('A1');
  for (const rows of [
    sheet.getRow(1).model.cells,
    sheet.model.rows[0].cells,
    book.model.worksheets[0].rows[0].cells,
  ]) {
    assert.equal(rows[0].style, rows[1].style);
    assert.notEqual(rows[0].style, rows[2].style);
    assert.notEqual(rows[0].style, a.style);
    rows[0].style.font.bold = false;
    assert.equal(rows[1].style.font.bold, false);
    assert.equal(rows[2].style.font.bold, true);
    assert.equal(a.font.bold, true);
  }
  const model = book.model;
  const copy = structuredClone(model);
  const shared = copy.worksheets[0].rows[0].cells[0].style;
  assert.equal(copy.worksheets[0].rows[1].cells[0].style, shared);
  assert.equal(copy.worksheets[1].rows[0].cells[0].style, shared);
  assert.notEqual(
    book.model.worksheets[0].rows[0].cells[0].style,
    model.worksheets[0].rows[0].cells[0].style,
  );
});

test('restoring a shared model style links only cells using that object within one transfer', () => {
  for (const scope of ['row', 'worksheet', 'workbook']) {
    const source = sharedModelSource();
    const sheet = source.getWorksheet('First');
    const target = new Workbook();
    let tab = target.addWorksheet('First');
    const model = structuredClone(
      scope === 'row' ? sheet.getRow(1).model : scope === 'worksheet' ? sheet.model : source.model,
    );
    const first = scope === 'workbook' ? model.worksheets[0] : model;
    const cells = scope === 'row' ? model.cells : first.rows[0].cells;
    cells[1].style = cells[0].style;
    if (scope === 'row') tab.getRow(1).model = model;
    if (scope === 'worksheet') tab.model = model;
    if (scope === 'workbook') {
      target.model = model;
      tab = target.getWorksheet('First');
    }
    const a = tab.getCell('A1'),
      b = tab.getCell('B1'),
      c = tab.getCell('C1');
    assert.equal(a.style, b.style);
    assert.notEqual(a.style, c.style);
    assert.notEqual(a.style, cells[0].style);
    cells[0].style.font.bold = false;
    assert.equal(a.font.bold, true);
    a.style.numFmt = '0.000';
    assert.equal(b.numFmt, '0.000');
    assert.equal(c.numFmt, '0%');
    assert.equal(cells[0].style.numFmt, '0%');
    assert.equal(sheet.getCell('A1').numFmt, '0%');
    if (scope !== 'row') assert.equal(tab.getCell('A2').style, a.style);
    if (scope === 'workbook')
      assert.equal(target.getWorksheet('Second').getCell('A1').style, a.style);
    a.numFmt = '0.0';
    assert.equal(b.numFmt, '0.000');
    a.style = { numFmt: '@' };
    assert.equal(b.numFmt, '0.000');
  }
});

test('a style taken from a live view remains shared, while unrelated default cells stay independent', () => {
  const sheet = new Workbook().addWorksheet('Styles');
  sheet.addRow([1, 2, 3, 4]);
  sheet.getCell('A1').font = { bold: true };
  sheet.getCell('B1').style = sheet.getCell('A1').style;
  sheet.model = sheet.model;
  sheet.getCell('A1').font.italic = true;
  assert.equal(sheet.getCell('B1').font.italic, true);
  sheet.getCell('C1').numFmt = '0%';
  assert.equal(sheet.getCell('D1').numFmt, undefined);
  assert.notEqual(sheet.getCell('C1').style, sheet.getCell('D1').style);
});

test('an imported shared style preserves its retained format and detaches on replacement', async () => {
  const book = await accountingWorkbook();
  const sheet = book.getWorksheet();
  const a = sheet.getCell('A1');
  const b = sheet.getCell('B9');
  assert.equal(a.style, b.style);
  const next = new Workbook();
  next.model = structuredClone(book.model);
  const first = next.getWorksheet().getCell('A1'),
    blank = next.getWorksheet().getCell('B9');
  assert.equal(first.style, blank.style);
  first.style.font = { bold: true };
  assert.equal(blank.font.bold, true);
  assert.deepEqual(a.font, { name: 'Calibri', size: 11 });
  assert.equal(exportedNumberFormats(await next.xlsx.writeBuffer()).cells.get('B9'), 5);
  first.font = { italic: true };
  assert.equal(blank.font.bold, true);
  assert.equal(exportedNumberFormats(await next.xlsx.writeBuffer()).cells.get('A1'), 5);
  blank.style = { numFmt: '0%' };
  assert.equal(first.model.style.numFmtId, 5);
  assert.equal(blank.model.style.numFmtId, undefined);
});

test('a failed row restore leaves existing shared cells and subsequent restores independent', () => {
  const sheet = sharedModelSource().getWorksheet();
  const row = sheet.getRow(1),
    prior = row.getCell(1);
  const model = row.model;
  model.cells[1].style = model.cells[0].style;
  model.cells[2].style.font.size = -1;
  assert.throws(() => {
    row.model = model;
  }, RangeError);
  assert.equal(row.getCell(1), prior);
  assert.equal(row.getCell(2).style, prior.style);
  model.cells[2].style.font.size = 12;
  row.model = model;
  const next = sheet.getRow(2);
  next.model = model;
  assert.equal(row.getCell(1).style, row.getCell(2).style);
  assert.notEqual(next.getCell(1).style, row.getCell(1).style);
  assert.notEqual(prior.style, row.getCell(1).style);
});

test('allocated merge followers and other cells retain the same editable style after model transfer', () => {
  for (const direct of [false, true]) {
    const book = new Workbook();
    const sheet = book.addWorksheet('Linked');
    const master = sheet.getCell('A1');
    master.value = 1;
    master.font = { bold: true };
    const follower = sheet.getCell('B1');
    if (direct) follower.merge(master);
    else sheet.mergeCells('A1:B1');
    sheet.getCell('C1').style = master.style;
    const target = new Workbook();
    target.model = structuredClone(book.model);
    const copy = target.getWorksheet();
    const linked = copy.getCell('B1');
    assert.equal(linked.master, copy.getCell('A1'));
    linked.style.numFmt = '0.00';
    assert.equal(copy.getCell('A1').numFmt, '0.00');
    assert.equal(copy.getCell('C1').numFmt, '0.00');
    assert.equal(master.numFmt, undefined);
    // A setter reaches the linked cells and leaves the third one alone.
    linked.numFmt = '0%';
    assert.equal(copy.getCell('A1').numFmt, '0%');
    assert.equal(copy.getCell('C1').numFmt, '0.00');
  }
});

test('explicitly shared empty styles stay connected without coupling untouched cells', () => {
  const sheet = new Workbook().addWorksheet('Empty');
  sheet.addRow([1, 2, 3, 4]);
  const empty = {};
  sheet.getCell('A1').style = empty;
  sheet.getCell('B1').style = empty;
  sheet.model = sheet.model;
  sheet.getCell('A1').style.numFmt = '0%';
  sheet.getCell('C1').numFmt = '0.000';
  assert.equal(sheet.getCell('B1').numFmt, '0%');
  assert.equal(sheet.getCell('D1').numFmt, undefined);
  sheet.getCell('A1').numFmt = '0.0';
  assert.equal(sheet.getCell('B1').numFmt, '0%');
});

function modelParts() {
  return {
    font: { bold: true },
    alignment: { horizontal: 'center' },
    protection: { hidden: true },
    border: { top: { style: 'thin' } },
    fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF112233' } },
  };
}

test('distinct styles preserve component identity within each snapshot and restored model', () => {
  for (const scope of ['row', 'sheet', 'book']) {
    const original = new Workbook();
    const sheet = original.addWorksheet('Data');
    sheet.addRow([1, 2, 3]);
    const parts = modelParts();
    const a = sheet.getCell('A1'),
      b = sheet.getCell('B1'),
      c = sheet.getCell('C1');
    a.style = { ...parts, numFmt: '0%' };
    b.style = { ...parts, numFmt: '0.00' };
    c.style = { ...structuredClone(parts), numFmt: '0%' };
    const owner = scope === 'row' ? sheet.getRow(1) : scope === 'sheet' ? sheet : original;
    const model = structuredClone(owner.model);
    const cells =
      scope === 'row'
        ? model.cells
        : scope === 'sheet'
          ? model.rows[0].cells
          : model.worksheets[0].rows[0].cells;
    for (const key of Object.keys(parts)) {
      assert.equal(cells[0].style[key], cells[1].style[key]);
      assert.notEqual(cells[0].style[key], cells[2].style[key]);
    }
    owner.model = model;
    const tab = original.getWorksheet();
    const [x, y, z] = ['A1', 'B1', 'C1'].map((addr) => tab.getCell(addr));
    assert.notEqual(x.style, y.style);
    assert.equal(y.numFmt, '0.00');
    for (const key of Object.keys(parts)) {
      assert.equal(x[key], y[key]);
      assert.notEqual(x[key], z[key]);
      assert.notEqual(x[key], parts[key]);
      assert.notEqual(x[key], cells[0].style[key]);
    }
    x.font.bold = false;
    x.alignment.horizontal = 'left';
    x.protection.hidden = false;
    x.border.top.style = 'thick';
    x.fill.fgColor.argb = 'FFCCBB11';
    assert.deepEqual(
      [
        y.font.bold,
        y.alignment.horizontal,
        y.protection.hidden,
        y.border.top.style,
        y.fill.fgColor.argb,
      ],
      [false, 'left', false, 'thick', 'FFCCBB11'],
    );
    assert.deepEqual(z.style, { ...modelParts(), numFmt: '0%' });
    assert.deepEqual(parts, modelParts());
    assert.equal(cells[0].style.font.bold, true);
    assert.throws(() => {
      y.font = { size: -3 };
    }, RangeError);
    assert.equal(x.font, y.font);
    y.font = { italic: true };
    assert.notEqual(x.font, y.font);
    assert.equal(x.border, y.border);
    assert.equal(x.fill, y.fill);
    assert.equal(x.protection, y.protection);
    assert.equal(x.alignment, y.alignment);
  }
});

test('a model keeps components assigned directly across tabs, including when an entire style is also shared', () => {
  const book = new Workbook();
  const first = book.addWorksheet('First'),
    other = book.addWorksheet('Other');
  const parts = modelParts();
  const a = first.getCell('A1');
  const b = other.getCell('A1');
  for (const [key, value] of Object.entries(parts)) {
    a[key] = value;
    b[key] = value;
  }
  first.getCell('A2').style = a.style;
  const copy = new Workbook();
  copy.model = book.model;
  const left = copy.getWorksheet('First').getCell('A1'),
    right = copy.getWorksheet('Other').getCell('A1');
  assert.equal(left.style, copy.getWorksheet('First').getCell('A2').style);
  assert.notEqual(left.style, right.style);
  for (const key of Object.keys(parts)) assert.equal(left[key], right[key]);
  left.border.top.style = 'medium';
  assert.equal(right.border.top.style, 'medium');
  assert.equal(parts.border.top.style, 'thin');
});

test('model transfer preserves unopened imported component links and separate local fields on re-export', async () => {
  const source = await new Workbook().xlsx.load(await componentWorkbook());
  const copy = new Workbook();
  copy.model = structuredClone(source.model);
  const a = copy.getWorksheet().getCell('A1');
  a.font.size = 21;
  a.border.left.color.indexed = 7;
  a.fill.fgColor.argb = 'FF987654';
  a.protection.hidden = false;
  a.alignment.horizontal = 'right';
  const reread = await new Workbook().xlsx.load(await copy.xlsx.writeBuffer());
  const b = reread.getWorksheet().getCell('B1');
  assert.equal(b.font.size, 21);
  assert.equal(b.border.left.color.indexed, 7);
  assert.equal(b.fill.fgColor.argb, 'FF987654');
  assert.equal(b.protection.hidden, true);
  assert.equal(b.alignment.horizontal, 'left');
  assert.equal(source.getWorksheet().getCell('B1').font.size, 12);
});

test('caller-supplied component links survive restore, repeated capture and clearing one field', async () => {
  const book = await accountingWorkbook();
  const sheet = book.getWorksheet();
  const model = sheet.getRow(1).model;
  const parts = modelParts();
  for (const cell of model.cells) Object.assign(cell.style, parts);
  const row = sheet.getRow(1);
  row.model = model;
  const [a, b, c] = [1, 2, 3].map((n) => row.getCell(n));
  a.protection.hidden = false;
  a.alignment.horizontal = 'right';
  assert.equal(parts.protection.hidden, true);
  const after = row.model.cells;
  assert.equal(after[1].style.protection.hidden, false);
  assert.equal(after[2].style.alignment.horizontal, 'right');
  assert.equal(after[0].style.font, after[1].style.font);
  assert.equal(after[0].style.numFmtId, 5);
  b.fill = undefined;
  a.fill.fgColor.argb = 'FFAABBCC';
  assert.equal(b.fill, undefined);
  assert.equal(c.fill.fgColor.argb, 'FFAABBCC');
  a.font.size = -1;
  assert.throws(() => c.model, RangeError);
  a.font.size = 12;
  assert.equal(exportedNumberFormats(await book.xlsx.writeBuffer()).cells.get('A1'), 5);
});

test('capturing model links evaluates a style field getter once and never aliases two different fields', () => {
  const sheet = new Workbook().addWorksheet();
  const shared = {};
  let reads = 0;
  sheet.getCell('A1').style = {
    get font() {
      reads++;
      return shared;
    },
    alignment: shared,
  };
  sheet.getCell('B1').font = shared;
  reads = 0;
  const cells = sheet.model.rows[0].cells;
  assert.equal(reads, 1);
  assert.equal(cells[0].style.font, cells[1].style.font);
  assert.notEqual(cells[0].style.font, cells[0].style.alignment);
});

test('an allocated merge follower keeps component links to another style after a workbook copy', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const parts = modelParts();
  sheet.getCell('A1').style = { ...parts, numFmt: '0%' };
  sheet.getCell('C1').style = { ...parts, numFmt: '0.00' };
  sheet.mergeCells('A1:B1');
  assert.equal(sheet.getCell('B1').master.address, 'A1');
  const copy = new Workbook();
  copy.model = book.model;
  const tab = copy.getWorksheet();
  tab.getCell('B1').font.italic = true;
  assert.equal(tab.getCell('A1').font.italic, true);
  assert.equal(tab.getCell('C1').font.italic, true);
  assert.equal(tab.getCell('C1').numFmt, '0.00');
  assert.equal(parts.font.italic, undefined);
});

test('an invalid component cannot publish earlier staged links or alter the original row', () => {
  const sheet = new Workbook().addWorksheet();
  const row = sheet.addRow([1, 2, 3]);
  const original = row.getCell(1);
  const model = row.model;
  const shared = { size: 11 };
  let reads = 0;
  for (const { style } of model.cells)
    Object.defineProperty(style, 'font', {
      enumerable: true,
      get() {
        reads++;
        return shared;
      },
    });
  model.cells[2].style.alignment = { indent: 999 };
  assert.throws(() => {
    row.model = model;
  }, RangeError);
  assert.equal(row.getCell(1), original);
  assert.equal(original.font, undefined);
  reads = 0;
  delete model.cells[2].style.alignment;
  row.model = model;
  assert.equal(reads, 3);
  assert.equal(row.getCell(1).font, row.getCell(3).font);
  row.getCell(1).font.size = 20;
  assert.equal(shared.size, 11);
});

for (const whole of [true, false]) {
  test(`detached models retain ${whole ? 'whole styles' : 'components'} across axes and copy the restored row`, () => {
    const book = new Workbook();
    const sheet = book.addWorksheet('Axis');
    const row = sheet.addRow([1, 2]);
    const column = sheet.getColumn(1);
    column.width = 20;
    const parts = modelParts();
    const shared = { ...parts, numFmt: '0%' };
    for (const owner of [row, column, row.getCell(1)]) owner.style = whole ? shared : { ...shared };
    row.getCell(2).style = structuredClone(shared);

    for (const scope of ['row', 'sheet', 'book']) {
      const model = structuredClone({ row, sheet, book }[scope].model);
      const tab = scope === 'book' ? model.worksheets[0] : model;
      const record = scope === 'row' ? model : tab.rows[0];
      const style = record.cells[0].style;
      assert.equal(record.style === style, whole);
      assert.equal(record.style.font, style.font);
      assert.notEqual(record.cells[1].style.font, style.font);
      if (scope !== 'row') {
        assert.equal(tab.cols[0].style === style, whole);
        assert.equal(tab.cols[0].style.font, style.font);
      }
      const copy = new Workbook();
      if (scope === 'book') copy.model = model;
      else if (scope === 'sheet') copy.addWorksheet('Axis').model = model;
      else copy.addWorksheet('Axis').getRow(1).model = model;
      const target = copy.getWorksheet();
      const cell = target.getCell('A1');
      cell.font.italic = true;
      cell.style.numFmt = '0.000';
      assert.equal(target.getRow(1).font.italic, undefined);
      assert.equal(target.getRow(1).numFmt, '0%');
      assert.equal(target.getCell('B1').font.italic, undefined);
      assert.equal(style.font.italic, undefined);
      assert.equal(shared.font.italic, undefined);
      if (scope === 'row') continue;
      const axis = target.getColumn(1);
      for (const key of Object.keys(parts)) {
        assert.equal(cell[key], axis[key]);
        assert.notEqual(cell[key], target.getRow(1)[key]);
      }
      assert.equal(axis.numFmt, whole ? '0.000' : '0%');
      assert.equal(target.getCell('A2').numFmt, axis.numFmt);
      assert.equal(target.getCell('A2').font.italic, true);
      const format = axis.numFmt;
      cell.numFmt = '0.0';
      assert.equal(axis.numFmt, format);
      assert.equal(cell.font, axis.font);
    }
  });
}

test('grouped columns and allocated merge followers retain shared styles across worksheets without linking defaults', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Source');
  sheet.addRow([1]);
  sheet.mergeCells('A1:B1');
  assert.equal(sheet.getCell('B1').master.address, 'A1');
  const other = book.addWorksheet('Other');
  other.getColumn(3).width = 20;
  other.getColumn(3).style = sheet.getCell('A1').style;
  const model = book.model;
  model.worksheets[1].cols[2].max = 4;
  const copy = new Workbook();
  copy.model = model;
  const columns = copy.getWorksheet('Other').columns;
  copy.getWorksheet('Source').getCell('B1').style.numFmt = '0%';
  assert.equal(columns[2].numFmt, '0%');
  assert.equal(columns[3].numFmt, '0%');
  columns[3].numFmt = '0.0';
  assert.equal(columns[2].numFmt, '0%');
  assert.equal(copy.getWorksheet('Source').getCell('A1').numFmt, '0%');
  columns[0].style.numFmt = '0.00';
  assert.equal(columns[1].numFmt, undefined);
  assert.equal(other.getColumn(3).numFmt, undefined);
});

test('a shared column style getter runs once during capture and a header snapshot is detached', () => {
  const sheet = new Workbook().addWorksheet();
  const column = sheet.getColumn(1);
  column.header = ['Original'];
  let reads = 0;
  const font = { bold: true };
  const style = {
    get font() {
      reads++;
      return font;
    },
  };
  column.style = style;
  sheet.getCell('A1').style = style;
  reads = 0;
  const model = sheet.model;
  assert.equal(reads, 1);
  model.cols[0].header[0] = 'Edited';
  assert.equal(column.header[0], 'Original');
  assert.equal(model.cols[0].style, model.rows[0].cells[0].style);
});

test('column links retain built-in IDs and a late invalid cell does not replace the original sheet', async () => {
  const book = await accountingWorkbook();
  const sheet = book.getWorksheet();
  const column = sheet.getColumn(5);
  const model = sheet.model;
  const cells = model.rows[0].cells;
  model.cols[4].style = cells[0].style;
  const last = cells.at(-1).style;
  last.numFmtId = -1;
  assert.throws(() => {
    sheet.model = model;
  }, /format id/i);
  assert.equal(sheet.getColumn(5), column);
  assert.equal(sheet.model.cols[4].style.numFmtId, 7);
  delete last.numFmtId;
  sheet.model = model;
  assert.equal(sheet.model.cols[4].style.numFmtId, 5);
  sheet.getCell('A1').numFmt = '0.0';
  assert.equal(sheet.getColumn(5).numFmt, undefined);
  assert.equal(sheet.model.cols[4].style.numFmtId, 5);
  sheet.getColumn(5).style.numFmt = '0%';
  assert.equal(sheet.getCell('A1').numFmt, '0.0');
  assert.equal(sheet.getCell('B9').numFmt, '0%');
  assert.equal(model.cols[4].style.numFmtId, 5);
});

test('nested color and edge links survive row, worksheet and workbook copies and repeated capture', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Colors');
  const row = sheet.addRow([1, 2, 3, 4]);
  const color = { argb: 'aabbcc' };
  const edge = { style: 'thin', color };
  row.getCell(1).style = { font: { bold: true, color }, border: { left: edge } };
  row.getCell(2).style = { font: { italic: true, color }, border: { right: edge } };
  row.getCell(3).fill = { type: 'pattern', pattern: 'solid', fgColor: color, bgColor: color };
  row.getCell(4).style = structuredClone(row.getCell(1).style);
  for (const scope of ['row', 'sheet', 'book']) {
    const source = structuredClone({ row, sheet, book }[scope].model);
    const tab = scope === 'book' ? source.worksheets[0] : source;
    const cells = (scope === 'row' ? source : tab.rows[0]).cells;
    const [a, b, c, d] = cells.map((cell) => cell.style);
    assert.equal(a.font.color.argb, 'FFAABBCC');
    assert.equal(a.font.color, b.font.color);
    assert.equal(a.font.color, c.fill.fgColor);
    assert.equal(a.font.color, c.fill.bgColor);
    assert.equal(a.font.color, a.border.left.color);
    assert.equal(a.border.left, b.border.right);
    assert.notEqual(a.font.color, d.font.color);
    assert.notEqual(a.border.left, d.border.left);
    const copy = new Workbook();
    if (scope === 'book') copy.model = source;
    else if (scope === 'sheet') copy.addWorksheet('Colors').model = source;
    else copy.addWorksheet('Colors').getRow(1).model = source;
    const restored = copy.getWorksheet().getRow(1);
    const [first, second, third, fourth] = [1, 2, 3, 4].map((n) => restored.getCell(n));
    first.font.color.argb = 'FF102030';
    first.border.left.style = 'medium';
    assert.equal(second.border.right.style, 'medium');
    assert.equal(second.border.right.color, third.fill.fgColor);
    assert.equal(second.font.color.argb, 'FF102030');
    assert.equal(third.fill.bgColor.argb, 'FF102030');
    assert.equal(fourth.font.color.argb, 'FFAABBCC');
    assert.equal(a.font.color.argb, 'FFAABBCC');
    assert.equal(edge.style, 'thin');
    assert.equal(color.argb, 'aabbcc');
    const next = restored.model.cells;
    assert.equal(next[0].style.font.color, next[1].style.border.right.color);
    assert.equal(next[0].style.border.left, next[1].style.border.right);
    second.font.color = { theme: 2 };
    first.font.color.argb = 'FF112233';
    assert.equal(second.font.color.theme, 2);
    assert.equal(second.border.right.color.argb, 'FF112233');
  }
});

test('a column can share a border edge and a color with cells on another tab while a restored row is independent', () => {
  const book = new Workbook();
  const first = book.addWorksheet('First');
  const second = book.addWorksheet('Second');
  const color = { theme: 4, tint: 0.25 };
  const edge = { color, style: 'dotted' };
  first.getColumn(1).border = { top: edge };
  first.getRow(1).font = { color };
  second.getCell('B2').style = { font: { color }, border: { bottom: edge } };
  const input = book.model;
  const left = input.worksheets[0],
    right = input.worksheets[1];
  assert.equal(left.cols[0].style.border.top, right.rows[0].cells[0].style.border.bottom);
  assert.equal(left.rows[0].style.font.color, left.cols[0].style.border.top.color);
  book.model = input;
  const column = book.getWorksheet('First').getColumn(1);
  const cell = book.getWorksheet('Second').getCell('B2');
  column.border.top.color.tint = -0.5;
  assert.equal(cell.font.color.tint, -0.5);
  assert.equal(cell.border.bottom, column.border.top);
  assert.equal(book.getWorksheet('First').getRow(1).font.color.tint, 0.25);
  assert.equal(color.tint, 0.25);
});

test('cell-only model copies keep internal color and edge links including gradient stop colors', () => {
  const sheet = new Workbook().addWorksheet();
  const color = { indexed: 4 },
    edge = { color, style: 'dashed' };
  const cell = sheet.getCell('A1');
  cell.style = {
    font: { color },
    border: { left: edge, top: edge },
    fill: {
      type: 'gradient',
      gradient: 'angle',
      degree: 30,
      stops: [
        { position: 0, color },
        { position: 1, color: { indexed: 5 } },
      ],
    },
  };
  const model = cell.model;
  assert.equal(model.style.font.color, model.style.fill.stops[0].color);
  assert.equal(model.style.border.top, model.style.border.left);
  cell.model = model;
  cell.font.color.indexed = 7;
  assert.equal(cell.fill.stops[0].color.indexed, 7);
  assert.equal(cell.border.top.color.indexed, 7);
  assert.equal(cell.border.top, cell.border.left);
  assert.equal(model.style.font.color.indexed, 4);
  assert.equal(color.indexed, 4);
});

test('nested style getters are read once per model operation and validated again for the next copy', () => {
  const sheet = new Workbook().addWorksheet();
  const row = sheet.addRow([1, 2]);
  let colorReads = 0,
    edgeReads = 0,
    value = '001122';
  const color = {
    get argb() {
      colorReads++;
      return value;
    },
  };
  const edge = {
    style: 'thin',
    get color() {
      edgeReads++;
      return color;
    },
  };
  row.getCell(1).style = { font: { color }, border: { top: edge } };
  row.getCell(2).style = { border: { bottom: edge } };
  colorReads = edgeReads = 0;
  const model = row.model;
  assert.equal(colorReads, 1);
  assert.equal(edgeReads, 1);
  assert.equal(model.cells[1].style.border.bottom.color.argb, 'FF001122');
  value = 'invalid';
  assert.throws(() => row.model, /hexadecimal/);
  const original = row.getCell(1);
  const bad = { style: 'thin', up: 3 };
  model.cells[0].style.border.left = bad;
  model.cells[1].style.border.diagonal = bad;
  assert.throws(() => {
    row.model = model;
  }, /style flag/i);
  assert.equal(row.getCell(1), original);
});

test('restoring caller linked colors keeps accounting IDs and does not publish a late invalid color', async () => {
  const book = await accountingWorkbook();
  const row = book.getWorksheet().getRow(1);
  const model = row.model;
  const color = { argb: 'abcdef' };
  model.cells[0].style.font = { color };
  model.cells[1].style.fill = { type: 'pattern', pattern: 'solid', fgColor: color };
  model.cells[2].style.border = { left: { color: { theme: 55 } } };
  const old = row.getCell(1);
  assert.throws(() => {
    row.model = model;
  }, RangeError);
  assert.equal(row.getCell(1), old);
  delete model.cells[2].style.border;
  row.model = model;
  row.getCell(1).font.color.argb = 'FFABC123';
  assert.equal(row.getCell(2).fill.fgColor.argb, 'FFABC123');
  assert.equal(row.getCell(1).model.style.numFmtId, 5);
  assert.equal(color.argb, 'abcdef');
  assert.equal(exportedNumberFormats(await book.xlsx.writeBuffer()).cells.get('A1'), 5);
});

test('opening two independent inherited style views does not link their frozen colors or edges in a model', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.addRow([1]);
  sheet.getCell('A1').style = {
    font: { color: { argb: 'FF112233' } },
    border: { left: { style: 'thin', color: { indexed: 3 } } },
    fill: { type: 'pattern', pattern: 'solid', fgColor: { theme: 1 } },
  };
  sheet.addRows([[2], [3]], 'i');
  const a = sheet.getCell('A2'),
    b = sheet.getCell('A3');
  assert.notEqual(a.style, b.style);
  for (let i = 0; i < 2; i++) {
    const [, first, second] = sheet.model.rows.map((row) => row.cells[0].style);
    assert.notEqual(first.font.color, second.font.color);
    assert.notEqual(first.border.left, second.border.left);
    assert.notEqual(first.fill.fgColor, second.fill.fgColor);
    a.alignment = { horizontal: 'center' };
    b.alignment = { horizontal: 'center' };
  }
  sheet.model = sheet.model;
  sheet.getCell('A2').font.color.argb = 'FF445566';
  assert.equal(sheet.getCell('A3').font.color.argb, 'FF112233');
});

function linkedGradients() {
  const center = { left: 0.25, top: 0.5 };
  const stops = [
    { position: 0, color: { argb: 'FF112233' } },
    { position: 1, color: { argb: 'FF445566' } },
  ];
  const path = { type: 'gradient', gradient: 'path', center, stops };
  const angle = { type: 'gradient', gradient: 'angle', degree: 40, stops };
  const other = { ...path, stops: [stops[0], structuredClone(stops[1])] };
  return [path, angle, other, structuredClone(path)];
}

test('model transfers keep gradient arrays, individual stops and path centers linked independently', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Gradients');
  const row = sheet.addRow([1, 2, 3, 4]);
  const fills = linkedGradients();
  fills.forEach((fill, i) => {
    row.getCell(i + 1).fill = fill;
  });
  for (const scope of ['row', 'sheet', 'book']) {
    const input = structuredClone({ row, sheet, book }[scope].model);
    const tab = scope === 'book' ? input.worksheets[0] : input;
    const cells = (scope === 'row' ? input : tab.rows[0]).cells;
    const [a, b, c, d] = cells.map((cell) => cell.style.fill);
    assert.equal(a.stops, b.stops);
    assert.equal(a.center, c.center);
    assert.notEqual(a.stops, c.stops);
    assert.equal(a.stops[0], c.stops[0]);
    assert.notEqual(a.stops[1], c.stops[1]);
    assert.notEqual(a.center, d.center);
    const copy = new Workbook();
    if (scope === 'book') copy.model = input;
    else if (scope === 'sheet') copy.addWorksheet('Gradients').model = input;
    else copy.addWorksheet('Gradients').getRow(1).model = input;
    const target = copy.getWorksheet().getRow(1);
    const [x, y, z, w] = [1, 2, 3, 4].map((n) => target.getCell(n).fill);
    x.center.left = 0.75;
    x.stops[0].position = 0.1;
    x.stops.splice(1, 0, { position: 0.5, color: { argb: 'FFAABBCC' } });
    assert.equal(y.stops, x.stops);
    assert.equal(y.stops.length, 3);
    assert.equal(z.center.left, 0.75);
    assert.deepEqual(
      z.stops.map((s) => s.position),
      [0.1, 1],
    );
    assert.deepEqual(w, fills[3]);
    assert.deepEqual(a, fills[3]);
    assert.deepEqual(fills[0], fills[3]);
    const next = target.model.cells.map((cell) => cell.style.fill);
    assert.equal(next[0].stops, next[1].stops);
    assert.equal(next[0].stops[0], next[2].stops[0]);
    assert.equal(next[0].center, next[2].center);
    y.stops = y.stops.slice();
    y.stops.pop();
    assert.equal(x.stops.length, 3);
    assert.equal(y.stops[0], z.stops[0]);
  }
});

test('column and cell gradients share across tabs, preserve asymmetric bounds and leave restored row styles independent', () => {
  const book = new Workbook();
  const first = book.addWorksheet('First');
  const other = book.addWorksheet('Other');
  const [path, angle, partial] = linkedGradients();
  Object.assign(path.center, { right: 0.25, bottom: 0.8 });
  first.getColumn(1).fill = path;
  first.getRow(1).fill = partial;
  other.getCell('B1').style = { fill: angle, font: { color: path.stops[0].color } };
  other.getCell('C1').fill = partial;
  const input = book.model;
  const source = input.worksheets[0].cols[0].style.fill;
  assert.deepEqual(source.center, { left: 0.25, top: 0.5, bottom: 0.8 });
  assert.equal(source.center, input.worksheets[0].rows[0].style.fill.center);
  book.model = input;
  const column = book.getWorksheet('First').getColumn(1);
  const row = book.getWorksheet('First').getRow(1);
  const b = book.getWorksheet('Other').getCell('B1');
  const c = book.getWorksheet('Other').getCell('C1');
  column.fill.center.bottom = 0.9;
  column.fill.stops[0].position = 0.3;
  b.font.color.argb = 'FF010203';
  assert.equal(column.fill.stops, b.fill.stops);
  assert.equal(c.fill.center.bottom, 0.9);
  assert.equal(c.fill.stops[0].position, 0.3);
  assert.equal(c.fill.stops[0].color.argb, 'FF010203');
  assert.equal(row.fill.center.bottom, 0.8);
  assert.equal(row.fill.stops[0].position, 0);
  assert.equal(source.center.bottom, 0.8);
});

test('gradient capture reads shared stop, array and center getters once and revalidates later edits', () => {
  const row = new Workbook().addWorksheet().addRow([1, 2, 3]);
  const [path, angle, partial] = linkedGradients();
  const stop = path.stops[0];
  let arrayReads = 0,
    stopReads = 0,
    centerReads = 0,
    position = 0;
  Object.defineProperty(path.stops, 0, {
    enumerable: true,
    get() {
      arrayReads++;
      return stop;
    },
  });
  Object.defineProperty(stop, 'position', {
    enumerable: true,
    get() {
      stopReads++;
      return position;
    },
  });
  Object.defineProperty(path.center, 'left', {
    enumerable: true,
    get() {
      centerReads++;
      return 0.5;
    },
  });
  row.getCell(1).fill = path;
  row.getCell(2).fill = angle;
  row.getCell(3).fill = partial;
  arrayReads = stopReads = centerReads = 0;
  const model = row.model;
  assert.deepEqual([arrayReads, stopReads, centerReads], [1, 1, 1]);
  assert.equal(model.cells[0].style.fill.stops[0], model.cells[2].style.fill.stops[0]);
  position = 1.2;
  assert.throws(() => row.model, RangeError);
});

test('restoring caller-supplied gradient links validates the last fill before changing a row', async () => {
  const book = await accountingWorkbook();
  const row = book.getWorksheet().getRow(1);
  const first = row.getCell(1);
  const model = row.model;
  const [path, angle, partial] = linkedGradients();
  model.cells[0].style.fill = path;
  model.cells[1].style.fill = angle;
  model.cells[2].style.fill = partial;
  partial.stops[1].position = -1;
  assert.throws(() => {
    row.model = model;
  }, RangeError);
  assert.equal(row.getCell(1), first);
  partial.stops[1].position = 1;
  row.model = model;
  assert.equal(row.getCell(1).fill.stops, row.getCell(2).fill.stops);
  row.getCell(2).fill.stops[0].position = 0.2;
  assert.equal(row.getCell(3).fill.stops[0].position, 0.2);
  assert.equal(path.stops[0].position, 0);
  assert.equal(row.getCell(1).model.style.numFmtId, 5);
  assert.equal(exportedNumberFormats(await book.xlsx.writeBuffer()).cells.get('A1'), 5);
});

test('a cell model preserves repeated stops and distinct stops sharing only a color', () => {
  const cell = new Workbook().addWorksheet().getCell('A1');
  const [path] = linkedGradients();
  const stop = path.stops[0];
  path.stops.splice(1, 0, stop, { ...stop });
  cell.fill = path;
  const model = cell.model;
  assert.equal(model.style.fill.stops[0], model.style.fill.stops[1]);
  cell.model = model;
  const [a, b, c] = cell.fill.stops;
  assert.equal(a, b);
  assert.notEqual(b, c);
  assert.equal(b.color, c.color);
  a.position = 0.1;
  assert.equal(b.position, 0.1);
  assert.equal(c.position, 0);
  assert.equal(stop.position, 0);
});

test('independent inherited gradients remain separate after opening their style views', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.addRow([1]);
  sheet.getCell('A1').fill = linkedGradients()[0];
  sheet.addRows([[2], [3]], 'i');
  assert.notEqual(sheet.getCell('A2').style, sheet.getCell('A3').style);
  const [, a, b] = sheet.model.rows.map((row) => row.cells[0].style.fill);
  assert.notEqual(a.stops, b.stops);
  assert.notEqual(a.stops[0], b.stops[0]);
  assert.notEqual(a.center, b.center);
});
