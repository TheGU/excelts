import assert from 'node:assert/strict';
import { Readable } from 'node:stream';
import test from 'node:test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { Workbook, stream } from '@thegu/excelts';

function direct(links, options = {}) {
  const xml =
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData><row r="2"><c r="A2"><v>42</v></c></row></sheetData><hyperlinks>' +
    links +
    '</hyperlinks></worksheet>';
  return new stream.xlsx.WorksheetReader({
    workbook: new Workbook(),
    id: 1,
    iterator: Readable.from([xml]),
    options: { hyperlinks: 'cache', ...options },
  });
}
function link(ref) {
  return '<hyperlink ref="' + ref + '" r:id="rId1"/>';
}

test('a full-grid hyperlink takes one relationship and never expands the worksheet', async () => {
  const ref = '$a$1:$XFD$1048576';
  const reader = direct(link(ref), {
    worksheets: 'emit',
    limits: { maxCells: 1, maxRows: 1, maxRelationships: 1 },
  });
  const rows = [];
  for await (const row of reader) rows.push(row.number);
  assert.deepEqual(rows, [2]);
  assert.equal(reader.dimensions.bottom, 2);
  assert.equal(reader.dimensions.right, 1);
  assert.deepEqual(Object.keys(reader.hyperlinks), [ref]);
  assert.deepEqual(reader.hyperlinks[ref], { ref, rId: 'rId1' });
  await assert.rejects(
    direct(link(ref) + link('B1:C2'), { limits: { maxRelationships: 1 } }).read(),
    { code: 'LIMIT', limit: 'maxRelationships' },
  );
});

test('link-only events keep the original reference and destination', async () => {
  const location = "'Other'!C4";
  const reader = direct(
    link('$XFD$1048576:$XFD$1048576') + '<hyperlink ref="b2:D5" location="' + location + '"/>',
    { hyperlinks: 'emit' },
  );
  const events = [];
  reader.on('row', () => assert.fail('unexpected row'));
  reader.on('hyperlink', (value) => events.push(value));
  await reader.read();
  assert.deepEqual(events, [
    { ref: '$XFD$1048576:$XFD$1048576', rId: 'rId1' },
    { ref: 'b2:D5', location },
  ]);
  assert.equal(reader.hyperlinks, undefined);
  const raw = direct('<hyperlink ref="A1:B2" location="Bad!A0"/><hyperlink ref="C1"/>');
  await raw.read();
  assert.deepEqual({ ...raw.hyperlinks }, { 'A1:B2': { ref: 'A1:B2', location: 'Bad!A0' } });
});

test('malformed or non-local link references are skipped', async () => {
  for (const ref of [
    'A1:',
    ':B2',
    'A1:B2:C3',
    'A1:XFE2',
    'A1:B1048577',
    'A0:B2',
    '1:4',
    'B:D',
    'B2:A1',
    'A1:Other!C3',
    'A1 B2',
    'A1:B2 C2:D3',
    ':'.repeat(4096),
  ]) {
    const reader = direct(link(ref) + link('D4'));
    await reader.read();
    assert.deepEqual(Object.keys(reader.hyperlinks), ['D4'], ref);
  }
});

test('archive sheets expose range references and document imports link their cells', async () => {
  const book = new Workbook();
  book.addWorksheet('Links').getCell('A1').value = {
    text: 'Read',
    hyperlink: 'https://example.org/report',
  };
  const files = unzipSync(await book.xlsx.writeBuffer());
  const path = 'xl/worksheets/sheet1.xml';
  const xml = strFromU8(files[path]).replace(/(<hyperlink\b[^>]*\bref=")A1"/, '$1A1:B2"');
  assert.match(xml, /hyperlink\b[^>]*ref="A1:B2"/);
  files[path] = strToU8(xml);
  const bytes = zipSync(files);
  const links = [{ ref: 'A1:B2', rId: 'rId1' }];
  for (const hyperlinks of ['cache', 'emit']) {
    const reader = new stream.xlsx.WorkbookReader(Readable.from([bytes]), { hyperlinks });
    const emitted = [];
    const rows = [];
    let worksheet;
    reader.on('worksheet', (sheet) => {
      worksheet = sheet;
      sheet.on('row', (row) => rows.push(row.getCell(1).value));
      sheet.on('hyperlink', (value) => emitted.push(value));
    });
    await reader.read();
    assert.deepEqual(rows, ['Read']);
    assert.deepEqual(emitted, hyperlinks === 'emit' ? links : []);
    assert.deepEqual(
      Object.values(worksheet.hyperlinks ?? {}),
      hyperlinks === 'cache' ? links : [],
    );
  }
  const copy = await new Workbook().xlsx.load(bytes);
  const hyperlink = 'https://example.org/report';
  assert.deepEqual(copy.getWorksheet().getCell('A1').value, { text: 'Read', hyperlink });
  assert.deepEqual(copy.getWorksheet().getCell('B2').value, { text: '', hyperlink });
});

test('a link on a range reaches its cells, a merge master and only existing cells of a long one', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  sheet.getCell('A1').value = 'one';
  sheet.getCell('A2').value = 2;
  sheet.getCell('C1').value = 'merged';
  sheet.mergeCells('C1:D2');
  sheet.getCell('E2').value = 'far';
  sheet.getCell('E5000').value = { formula: '1+1', result: 2 };
  const parts = unzipSync(await book.xlsx.writeBuffer());
  const path = 'xl/worksheets/sheet1.xml';
  const refs = ['A1:A4', 'C1:D2', 'E1:E1048576'];
  const links = refs.map((ref, i) => `<hyperlink ref="${ref}" location="Data!A${i + 1}"/>`);
  parts[path] = strToU8(
    strFromU8(parts[path]).replace(
      '</mergeCells>',
      `</mergeCells><hyperlinks>${links.join('')}</hyperlinks>`,
    ),
  );
  const bytes = zipSync(parts);
  const loaded = (await new Workbook().xlsx.load(bytes)).getWorksheet();
  assert.deepEqual(
    ['A1', 'A2', 'A3', 'A4'].map((ref) => loaded.getCell(ref).value),
    ['one', 2, '', ''].map((text) => ({ text, hyperlink: '#Data!A1' })),
  );
  assert.deepEqual(loaded.getCell('C1').value, { text: 'merged', hyperlink: '#Data!A2' });
  assert.equal(loaded.getCell('D2').master, loaded.getCell('C1'));
  assert.equal(loaded.getCell('E2').hyperlink, '#Data!A3');
  assert.equal(loaded.getCell('E5000').hyperlink, '#Data!A3');
  assert.equal(loaded.findCell('E1'), undefined);
  assert.equal(loaded.findRow(3).findCell(5), undefined);
  // Cells that a link creates count against the limit, as do overlapping ranges.
  await assert.rejects(new Workbook().xlsx.load(bytes, { limits: { maxCells: 8 } }), {
    code: 'LIMIT',
    limit: 'maxCells',
  });
  const overlap = '<hyperlink ref="A1:A1001" location="Data!A1"/>'.repeat(20);
  parts[path] = strToU8(strFromU8(parts[path]).replace('</hyperlinks>', `${overlap}</hyperlinks>`));
  await assert.rejects(new Workbook().xlsx.load(zipSync(parts), { limits: { maxCells: 20 } }), {
    code: 'LIMIT',
    limit: 'maxCells',
  });
});

test('large links walk only the cells near their range', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  for (let row = 1; row <= 200; row++) sheet.addRow([row]);
  sheet.getCell('D7').value = 'near';
  const parts = unzipSync(await book.xlsx.writeBuffer());
  const path = 'xl/worksheets/sheet1.xml';
  const refs = [...Array(50).fill('C1:C1048576'), 'D1:D1048576', 'A150:XFD150'];
  const links = refs.map((ref) => `<hyperlink ref="${ref}" location="Data!A1"/>`);
  parts[path] = strToU8(
    strFromU8(parts[path]).replace(
      '</sheetData>',
      `</sheetData><hyperlinks>${links.join('')}</hyperlinks>`,
    ),
  );
  const row = Object.getPrototypeOf(sheet.getRow(1));
  const { allocatedCells } = row;
  let walks = 0;
  row.allocatedCells = function () {
    walks++;
    return allocatedCells.call(this);
  };
  let loaded;
  try {
    // The links examine only D7, A150 and their two lines.
    loaded = await new Workbook().xlsx.load(zipSync(parts), { limits: { maxCells: 201 } });
  } finally {
    row.allocatedCells = allocatedCells;
  }
  assert.ok(walks <= 400, `${walks} row walks`);
  const data = loaded.getWorksheet();
  assert.equal(data.getCell('D7').hyperlink, '#Data!A1');
  assert.equal(data.getCell('A150').hyperlink, '#Data!A1');
  assert.equal(data.getCell('A149').value, 149);
});

test('a model assignment checks and shortens the sheet name as before', () => {
  const sheet = new Workbook().addWorksheet('Data');
  for (const name of ['a/b', '', 'History', "'a"]) {
    assert.throws(() => (sheet.model = { ...sheet.model, name }), JSON.stringify(name));
    assert.equal(sheet.name, 'Data');
  }
  sheet.model = { ...sheet.model, name: 'n'.repeat(40) };
  assert.equal(sheet.name, 'n'.repeat(31));
});
