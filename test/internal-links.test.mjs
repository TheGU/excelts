import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook, stream } from '@thegu/excelts';
import { unzipSync, strFromU8, strToU8, zipSync } from 'fflate';
import { Readable } from 'node:stream';

const sheetPath = 'xl/worksheets/sheet1.xml';
const rels = 'xl/worksheets/_rels/sheet1.xml.rels';
const link = { text: 'Other', hyperlink: "#'O''Brien & Co'!$A$2:B5", tooltip: 'Open “Report”' };
// ExcelJS and older releases wrote a location beside an external relationship.
function related(parts, location) {
  const xml = strFromU8(parts[sheetPath]).replace(
    /location="[^"]*"/,
    `r:id="rId1" location="${location}"`,
  );
  parts[rels] = strToU8(
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="#Data!A1" TargetMode="External"/></Relationships>',
  );
  return xml;
}

test('the relationship form of an internal link loads and saves as a location', async () => {
  const book = new Workbook();
  book.addWorksheet('Index').addRow([{ text: 'Data', hyperlink: '#Data!A1' }]);
  book.addWorksheet('Data');
  const parts = unzipSync(await book.xlsx.writeBuffer());
  parts[sheetPath] = strToU8(related(parts, '#Data!A1'));
  const copy = await new Workbook().xlsx.load(zipSync(parts));
  assert.equal(copy.getWorksheet('Index').getCell('A1').hyperlink, '#Data!A1');
  const saved = unzipSync(await copy.xlsx.writeBuffer());
  assert.equal(saved[rels], undefined);
  assert.match(strFromU8(saved[sheetPath]), /<hyperlink ref="A1" location="Data!A1"\/>/);
});

test('internal hyperlink ranges survive document and streaming exports', async () => {
  for (const book of [new Workbook(), new stream.xlsx.WorkbookWriter()]) {
    const sheet = book.addWorksheet('Index');
    sheet
      .addRow([
        link,
        { text: 'here', hyperlink: '#B3' },
        { text: 'other', hyperlink: '#Details!A1' },
        { text: 'crossed', hyperlink: '#Details!A2:B1' },
        { text: 'reversed', hyperlink: "#'O''Brien & Co'!$D$6:$B$3" },
      ])
      .commit();
    book.addWorksheet("O'Brien & Co").addRow([1]).commit();
    book.addWorksheet('Details').addRow([2]).commit();
    const bytes = book.commit
      ? await book.commit().then(() => book.stream.read())
      : await book.xlsx.writeBuffer();
    const parts = unzipSync(bytes);
    assert.match(
      strFromU8(parts[sheetPath]),
      /<hyperlink ref="A1" location="&apos;O&apos;&apos;Brien &amp; Co&apos;!\$A\$2:B5" tooltip=/,
    );
    assert.doesNotMatch(strFromU8(parts[sheetPath]), /r:id=|location="#/);
    assert.equal(parts[rels], undefined);
    const loaded = await new Workbook().xlsx.load(bytes);
    assert.deepEqual(loaded.getWorksheet().getCell('A1').value, link);
    assert.equal(loaded.getWorksheet().getCell('B1').hyperlink, '#B3');
    assert.equal(loaded.getWorksheet().getCell('C1').hyperlink, '#Details!A1');
    assert.equal(loaded.getWorksheet().getCell('D1').hyperlink, '#Details!A2:B1');
    assert.equal(loaded.getWorksheet().getCell('E1').hyperlink, "#'O''Brien & Co'!$D$6:$B$3");
  }
});
test('location-only workbook links import without a relationship, which otherwise wins', async () => {
  const book = new Workbook();
  book.addWorksheet('Index').addRow([{ text: 'Data', hyperlink: '#Data!A1' }]);
  book.addWorksheet('Data').addRow([2]);
  const parts = unzipSync(await book.xlsx.writeBuffer());
  const locationOnly = strFromU8(parts[sheetPath]);
  parts[sheetPath] = strToU8(related(parts, 'Data!A2'));
  const conflict = await new Workbook().xlsx.load(zipSync(parts));
  assert.equal(conflict.getWorksheet().getCell('A1').hyperlink, '#Data!A1');
  delete parts[rels];
  parts[sheetPath] = strToU8(locationOnly);
  const bytes = zipSync(parts);
  const copy = await new Workbook().xlsx.load(bytes);
  assert.equal(copy.getWorksheet().getCell('A1').hyperlink, '#Data!A1');
  const reader = new stream.xlsx.WorkbookReader(Readable.from([bytes]), { hyperlinks: 'cache' });
  for await (const sheet of reader) {
    await sheet.read();
    if (sheet.id === 1) assert.equal(sheet.hyperlinks.A1.location, 'Data!A1');
  }
});
test('internal links to whole axes preserve spelling and never allocate the target', async () => {
  const targets = ['#A:XFD', '#1:1048576', '#Data!$3:5', "#'O''Brien & Co'!$a:$XFD"];
  const book = new Workbook();
  const sheet = book.addWorksheet('Index');
  sheet.addRow(targets.map((hyperlink) => ({ text: 'Jump', hyperlink })));
  book.addWorksheet('Data');
  book.addWorksheet("O'Brien & Co");
  const bytes = await book.xlsx.writeBuffer();
  const loaded = await new Workbook().xlsx.load(bytes, { limits: { maxCells: 4 } });
  assert.equal(loaded.getWorksheet('Data').rowCount, 0);
  assert.equal(loaded.getWorksheet("O'Brien & Co").columnCount, 0);
  for (const [i, target] of targets.entries())
    assert.equal(loaded.getWorksheet('Index').getCell(1, i + 1).hyperlink, target);
  const reader = new stream.xlsx.WorkbookReader(Readable.from([bytes]), { hyperlinks: 'cache' });
  let checked = 0;
  for await (const page of reader) {
    await page.read();
    if (page.id === 1) {
      for (const [i, target] of targets.entries()) {
        const ref = sheet.getCell(1, i + 1).address;
        assert.equal(page.hyperlinks[ref].location, target.slice(1));
        checked++;
      }
    }
  }
  assert.equal(checked, targets.length);
});

test('location-only axis links import without a relationship, which otherwise wins', async () => {
  const book = new Workbook();
  book.addWorksheet('Index').addRow([{ text: 'Rows', hyperlink: '#Data!A1' }]);
  book.addWorksheet('Data');
  const parts = unzipSync(await book.xlsx.writeBuffer());
  const locationOnly = strFromU8(parts[sheetPath]).replace('Data!A1', 'Data!$1:$3');
  assert.match(locationOnly, /location="Data!\$1:\$3"/);
  parts[sheetPath] = strToU8(related(parts, 'Data!$1:$3'));
  const conflict = await new Workbook().xlsx.load(zipSync(parts));
  assert.equal(conflict.getWorksheet().getCell('A1').hyperlink, '#Data!A1');
  delete parts[rels];
  parts[sheetPath] = strToU8(locationOnly);
  await book.xlsx.load(zipSync(parts));
  const held = book.getWorksheet('Index');
  assert.equal(held.getCell('A1').hyperlink, '#Data!$1:$3');
  for (const target of [
    'Data!$3:$1',
    'Data!$A:$XFE',
    'Data!0:1',
    'Data!A:1',
    '[Other.xlsx]Data!1:3',
    'Bad Name!A1',
    'Data!' + 'a'.repeat(300),
  ]) {
    parts[sheetPath] = strToU8(locationOnly.replace('Data!$1:$3', () => target));
    const copy = await new Workbook().xlsx.load(zipSync(parts));
    assert.equal(copy.getWorksheet('Index').getCell('A1').hyperlink, '#' + target);
  }
  // An empty location has no destination and an escaped control character is not XML-safe.
  for (const target of ['', 'Data!A1_x0001_']) {
    parts[sheetPath] = strToU8(locationOnly.replace('Data!$1:$3', () => target));
    const copy = await new Workbook().xlsx.load(zipSync(parts));
    assert.equal(copy.getWorksheet('Index').getCell('A1').value, 'Rows', target);
  }
});

test('unusual internal destinations are kept as inert text and only control characters are rejected', async () => {
  const targets = [
    '#',
    '#A0',
    '#XFE1',
    '#A1048577',
    '#R1C1',
    '#_xlnm.Print_Area',
    '#\\remote\\file',
    '#Data!',
    '#Data!_xlnm.Print_Area',
    '#Data!A0',
    '#Data!XFE1',
    '#Data!A1048577',
    '#Data!R1C1',
    '#Data!R',
    '#Data!C',
    '#Data!\\remote\\file',
    '#Data!Item Price',
    '#Data!Item#Price',
    '#Data!!Item.Price',
    '#[other.xlsx]Data!Item.Price',
    "#'bad''name!Item.Price",
    '#Data!Item.Price:Else',
    '#Data!' + 'a'.repeat(251),
    '#' + 'a'.repeat(256),
    '#Sheet!A2:Other!B1',
    '#Sheet!A2:B0',
    '#Sheet!XFE2:B1',
    '#Sheet!Z:A',
    '#Sheet!2:1',
    '#Sheet!A:XFE',
    '#Sheet!1:1048577',
    '#Sheet!1:A',
    '#Sheet!A1:B',
    '#Sheet!A:B:C',
    '#[Other.xlsx]Data!1:3',
    "#'bad'name'!A1",
    '#[other.xlsx]Data!A1',
    '#file:///x!A1',
    '#javascript:alert(1)',
    '#Data!A1;foo',
    '#Data!A1\n',
    '#Bad Name!A1',
    '#Data!A1_x0001_',
  ];
  for (const book of [new Workbook(), new stream.xlsx.WorkbookWriter()]) {
    const sheet = book.addWorksheet('Index');
    for (const hyperlink of targets) sheet.addRow([{ text: 'x', hyperlink }]).commit();
    const bytes = book.commit
      ? await book.commit().then(() => book.stream.read())
      : await book.xlsx.writeBuffer();
    const loaded = await new Workbook().xlsx.load(bytes);
    assert.deepEqual(
      targets.map((_, i) => loaded.getWorksheet().getCell(i + 1, 1).hyperlink),
      targets,
    );
    assert.equal(loaded.worksheets.length, 1);
    assert.deepEqual(loaded.definedNames.model, []);
  }
  const cell = new Workbook().addWorksheet().getCell('B2');
  cell.value = 'original';
  for (const hyperlink of ['#Data!A1\u0001', '#Data!A1\ufffe', '#' + 'a'.repeat(32_767)]) {
    assert.throws(() => {
      cell.value = { text: 'x', hyperlink };
    });
    assert.equal(cell.value, 'original');
  }
});

test('workbook name hyperlinks can precede their definitions in document and streaming sheets', async () => {
  for (const book of [new Workbook(), new stream.xlsx.WorkbookWriter()]) {
    const sheet = book.addWorksheet('Index');
    const names = ['Item.Price', '東京_円', 'N'.repeat(255)];
    sheet.addRow(names.map((name) => ({ text: name, hyperlink: '#' + name }))).commit();
    const data = book.addWorksheet('Data');
    for (const [i, name] of names.entries()) {
      data.getCell(i + 1, 1).value = i;
      data.getCell(i + 1, 1).name = name;
    }
    const bytes = book.commit
      ? await book.commit().then(() => book.stream.read())
      : await book.xlsx.writeBuffer();
    const copy = await new Workbook().xlsx.load(bytes);
    for (const [i, name] of names.entries()) {
      assert.equal(copy.getWorksheet('Index').getCell(1, i + 1).hyperlink, '#' + name);
      assert.equal(copy.getWorksheet('Data').getCell(i + 1, 1).name, name);
    }
  }
});

test('sheet-qualified name hyperlinks remain inert across document and stream transfers', async () => {
  const targets = [
    '#Data!Item.Price',
    "#'O''Brien & Co'!東京_円",
    "#'Sales!East'!_Price",
    '#Data!' + 'N'.repeat(250),
  ];
  for (const book of [new Workbook(), new stream.xlsx.WorkbookWriter()]) {
    const sheet = book.addWorksheet('Index');
    sheet.addRow(targets.map((hyperlink) => ({ text: 'Jump', hyperlink }))).commit();
    for (const name of ['Data', "O'Brien & Co", 'Sales!East'])
      book.addWorksheet(name).addRow(['x']).commit();
    const bytes = book.commit
      ? await book.commit().then(() => book.stream.read())
      : await book.xlsx.writeBuffer();
    const loaded = await new Workbook().xlsx.load(bytes);
    assert.deepEqual(loaded.definedNames.model, []);
    for (const [i, hyperlink] of targets.entries())
      assert.equal(loaded.getWorksheet('Index').getCell(1, i + 1).hyperlink, hyperlink);
    const reader = new stream.xlsx.WorkbookReader(Readable.from([bytes]), { hyperlinks: 'cache' });
    for await (const page of reader) {
      await page.read();
      if (page.id === 1) assert.equal(page.hyperlinks.B1.location, targets[1].slice(1));
    }
  }
});

test('location-only names and external references import and neither overrides a relationship', async () => {
  const book = new Workbook();
  book.addWorksheet('Index').addRow([{ text: 'Jump', hyperlink: '#Data!A1' }]);
  book.addWorksheet('Data').addRow([1]);
  const parts = unzipSync(await book.xlsx.writeBuffer());
  const locationOnly = strFromU8(parts[sheetPath]).replace('Data!A1', 'Data!Price');
  parts[sheetPath] = strToU8(related(parts, 'Data!Price'));
  const conflict = await new Workbook().xlsx.load(zipSync(parts));
  assert.equal(conflict.getWorksheet().getCell('A1').hyperlink, '#Data!A1');
  delete parts[rels];
  parts[sheetPath] = strToU8(locationOnly);
  const copy = await new Workbook().xlsx.load(zipSync(parts));
  assert.equal(copy.getWorksheet().getCell('A1').hyperlink, '#Data!Price');
  parts[sheetPath] = strToU8(locationOnly.replace('Data!Price', '[file.xlsx]Data!Price'));
  const external = await new Workbook().xlsx.load(zipSync(parts));
  assert.equal(external.getWorksheet().getCell('A1').hyperlink, '#[file.xlsx]Data!Price');
});

test('a location beside an external target is the fragment of the address', async () => {
  const book = new Workbook();
  book.addWorksheet('Index').addRow([{ text: 'Case', hyperlink: 'https://example.org/ui/' }]);
  const parts = unzipSync(await book.xlsx.writeBuffer());
  const xml = strFromU8(parts[sheetPath]);
  const relations = strFromU8(parts[rels]);
  for (const [target, location, expected] of [
    ['https://example.org/ui/', '/case/20', 'https://example.org/ui/#/case/20'],
    ['https://example.org/ui/', '#top', 'https://example.org/ui/#top'],
    ['book.xlsx', 'Sheet1!A1', 'book.xlsx#Sheet1!A1'],
    ['https://example.org/#kept', 'other', 'https://example.org/#kept'],
    ['https://example.org/ui/', '', 'https://example.org/ui/'],
  ]) {
    parts[sheetPath] = strToU8(xml.replace('r:id="rId1"', `r:id="rId1" location="${location}"`));
    parts[rels] = strToU8(relations.replace('https://example.org/ui/', target));
    const copy = await new Workbook().xlsx.load(zipSync(parts));
    assert.equal(copy.getWorksheet().getCell('A1').hyperlink, expected);
    const again = await new Workbook().xlsx.load(await copy.xlsx.writeBuffer());
    assert.equal(again.getWorksheet().getCell('A1').hyperlink, expected);
  }
});

test('a sheet and cell without a hash is a place in the workbook', async () => {
  const internal = ['Data!A1', "'My data'!b12"];
  const external = [
    'https://example.org/#!a1',
    'file:///x!A1',
    'dir/book.xlsx!A1',
    'C:\\book.xlsx!A1',
    'mailto:a!b1',
    'Data!A1:B2',
    'Data!Name',
    'a!b!C1',
  ];
  const targets = [...internal, ...external];
  const book = new Workbook();
  book.addWorksheet('Index').addRow(targets.map((hyperlink) => ({ text: 'x', hyperlink })));
  const bytes = await book.xlsx.writeBuffer();
  const parts = unzipSync(bytes);
  const xml = strFromU8(parts[sheetPath]);
  assert.match(xml, /<hyperlink ref="A1" location="Data!A1"\/>/);
  assert.match(xml, /<hyperlink ref="B1" location="&apos;My data&apos;!b12"\/>/);
  assert.equal(strFromU8(parts[rels]).match(/<Relationship /g).length, external.length);
  const loaded = await new Workbook().xlsx.load(bytes);
  assert.deepEqual(
    targets.map((_, i) => loaded.getWorksheet().getCell(1, i + 1).hyperlink),
    [...internal.map((target) => '#' + target), ...external],
  );
});
