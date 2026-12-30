import test from 'node:test';
import assert from 'node:assert/strict';
import { PassThrough } from 'node:stream';
import { Workbook, ValueType, stream } from '@thegu/excelts';
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';

const png = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=',
  'base64',
);
const other = Buffer.from([...png, 0]);
const text = (parts, path) => strFromU8(parts[path] ?? new Uint8Array());
const load = (data) => new Workbook().xlsx.load(data);
const value = (imageId, altText) => ({
  error: '#VALUE!',
  image: { imageId, ...(altText !== undefined && { altText }) },
});

function setup() {
  const book = new Workbook(),
    sheet = book.addWorksheet('One'),
    logo = book.addImage({ extension: 'png', buffer: png }),
    seal = book.addImage({ extension: 'png', buffer: other });
  return { book, sheet, logo, seal };
}
const bytes = (book, imageId) => Buffer.from(book.getImage(imageId).buffer);

// The chain an application follows from each cell to the bytes of its picture.
function pictures(parts) {
  const items = (path, tag) =>
    [...text(parts, path).matchAll(new RegExp(`<${tag}\\b[^>]*?(?:/>|>.*?</${tag}>)`, 'gs'))].map(
      (m) => m[0],
    );
  const metadata = text(parts, 'xl/metadata.xml');
  const section = (name) => metadata.match(new RegExp(`<${name}\\b.*?</${name}>`, 's'))?.[0] ?? '';
  const types = [...section('metadataTypes').matchAll(/name="(\w+)"/g)].map((m) => m[1]);
  const rich = metadata.match(/<futureMetadata name="XLRICHVALUE".*?<\/futureMetadata>/s)?.[0];
  const future = [...(rich ?? '').matchAll(/<xlrd:rvb i="(\d+)"\/>/g)].map((m) => +m[1]);
  const records = [...section('valueMetadata').matchAll(/<rc t="(\d+)" v="(\d+)"\/>/g)];
  const values = items('xl/richData/rdrichvalue.xml', 'rv').map((rv) => ({
    structure: +rv.match(/s="(\d+)"/)[1],
    v: [...rv.matchAll(/<v>(.*?)<\/v>/gs)].map((m) => m[1]),
  }));
  const structures = items('xl/richData/rdrichvaluestructure.xml', 's').map((s) =>
    [...s.matchAll(/<k n="([^"]+)"/g)].map((m) => m[1]),
  );
  const rels = items('xl/richData/richValueRel.xml', 'rel').map((r) => r.match(/r:id="(\w+)"/)[1]);
  const targets = Object.fromEntries(
    [
      ...text(parts, 'xl/richData/_rels/richValueRel.xml.rels').matchAll(
        /Id="(\w+)"[^>]*Target="([^"]+)"/g,
      ),
    ].map((m) => [m[1], m[2].replace('../', 'xl/')]),
  );
  const found = {};
  for (const path of Object.keys(parts).filter((p) => /worksheets\/sheet\d+\.xml$/.test(p)))
    for (const [, ref, vm] of text(parts, path).matchAll(
      /<c r="([A-Z]+\d+)"(?: s="\d+")? t="e" vm="(\d+)"><v>#VALUE!<\/v><\/c>/g,
    )) {
      const [, type, index] = records[vm - 1];
      assert.equal(types[type - 1], 'XLRICHVALUE');
      const rv = values[future[index]];
      const keys = structures[rv.structure];
      assert.equal(keys.length, rv.v.length);
      const at = (key) => rv.v[keys.indexOf(key)];
      found[`${path.match(/sheet\d+/)[0]}!${ref}`] = {
        bytes: Buffer.from(parts[targets[rels[at('_rvRel:LocalImageIdentifier')]]]),
        text: at('Text'),
      };
    }
  return { found, values, rels };
}

async function streamed(fill) {
  const out = new PassThrough(),
    chunks = [];
  out.on('data', (chunk) => chunks.push(chunk));
  const book = new stream.xlsx.WorkbookWriter({ stream: out });
  fill(book);
  await book.commit();
  return Buffer.concat(chunks);
}

test('a picture cell is an error value with the picture', () => {
  const { sheet, logo, seal } = setup();
  const input = { image: { imageId: logo, altText: 'Company logo' } };
  sheet.getCell('A1').value = input;
  assert.deepEqual(sheet.getCell('A1').value, value(logo, 'Company logo'));
  assert.equal(sheet.getCell('A1').type, ValueType.Error);
  assert.equal(sheet.getCell('A1').text, '#VALUE!');
  assert.deepEqual(input, { image: { imageId: logo, altText: 'Company logo' } });
  sheet.getCell('A2').value = { error: '#VALUE!', image: { imageId: String(seal), altText: null } };
  assert.equal(Number(sheet.getCell('A2').value.image.imageId), seal);
  sheet.getCell('A3').value = sheet.getCell('A1').value;
  assert.deepEqual(sheet.getCell('A3').value, value(logo, 'Company logo'));
  // A record that only looks similar stays JSON, as before.
  for (const [i, json] of [
    { image: 'a.png' },
    { image: {} },
    { image: { imageId: 0 }, a: 1 },
  ].entries()) {
    sheet.getCell(4 + i, 1).value = json;
    assert.equal(sheet.getCell(4 + i, 1).value, json);
    assert.equal(sheet.getCell(4 + i, 1).type, ValueType.String);
  }
});

test('a wrong picture throws before anything changes', () => {
  const { book, sheet, logo } = setup();
  const cell = sheet.getCell('B2');
  cell.value = 'kept';
  for (const [input, error] of [
    [{ image: { imageId: 7 } }, /Unknown workbook image/],
    [{ image: { imageId: 'logo' } }, RangeError],
    [{ image: { imageId: null } }, RangeError],
    [{ image: { imageId: logo, altText: 5 } }, TypeError],
    [{ error: '#VALUE!', image: 'a.png' }, TypeError],
    [{ error: '#N/A', image: { imageId: logo } }, RangeError],
    [{ image: { imageId: logo }, hyperlink: 'https://example.com/' }, TypeError],
    [{ formula: 'A1', result: { error: '#VALUE!', image: { imageId: logo } } }, TypeError],
  ]) {
    assert.throws(() => (cell.value = input), error);
    assert.equal(cell.value, 'kept');
  }
  const bad = { image: { imageId: 7 } };
  sheet.columns = [{ key: 'a' }, { key: 'b' }];
  for (const edit of [
    () => (sheet.getRow(2).values = ['new', bad]),
    () => sheet.addRow(['new', bad]),
    () => sheet.addRows([['new'], [bad]]),
    () => sheet.insertRow(1, ['new', bad]),
    () => sheet.spliceRows(1, 1, ['new', bad]),
    () => (sheet.getColumn(2).values = [undefined, 'new', bad]),
    () => (sheet.getColumn(2).header = ['new', bad]),
    () => (sheet.columns = [{ header: 'new' }, { header: bad }]),
    () => sheet.addTable({ name: 'T', ref: 'D1', columns: [{ name: 'a' }], rows: [[bad]] }),
  ]) {
    assert.throws(edit, /Unknown workbook image/, String(edit));
    assert.equal(sheet.rowCount, 2);
    assert.equal(sheet.getCell('B2').value, 'kept');
  }
  const table = sheet.addTable({ name: 'U', ref: 'F1', columns: [{ name: 'a' }], rows: [['x']] });
  assert.throws(() => table.addRow([bad]), /Unknown workbook image/);
  assert.throws(() => (cell.model = { address: 'B2', type: ValueType.Error, value: bad }));
  assert.equal(cell.value, 'kept');
  assert.throws(() => {
    const model = book.model;
    model.worksheets[0].rows[1].cells[0] = { address: 'B2', type: ValueType.Error, value: bad };
    book.model = model;
  }, /Unknown workbook image/);
});

test('picture cells are written as Excel stores them', async () => {
  const { book, sheet, logo, seal } = setup();
  sheet.getCell('A1').value = { image: { imageId: logo } };
  sheet.getCell('B1').value = { image: { imageId: logo } };
  sheet.getCell('C1').value = { image: { imageId: logo, altText: 'Logo <&>\n' } };
  book.addWorksheet('Two').getCell('A1').value = { image: { imageId: seal, altText: 'Seal' } };
  sheet.addImage(logo, 'E5:F8');
  const parts = unzipSync(await book.xlsx.writeBuffer());
  const { found, values, rels } = pictures(parts);
  assert.deepEqual(found, {
    'sheet1!A1': { bytes: png, text: undefined },
    'sheet1!B1': { bytes: png, text: undefined },
    'sheet1!C1': { bytes: png, text: 'Logo &lt;&amp;&gt;\n' },
    'sheet2!A1': { bytes: other, text: 'Seal' },
  });
  // One rich value for each picture and text, one relationship for each picture.
  assert.equal(values.length, 3);
  assert.equal(rels.length, 2);
  assert.equal(Object.keys(parts).filter((p) => p.startsWith('xl/media/')).length, 2);
  const links = text(parts, 'xl/_rels/workbook.xml.rels');
  for (const target of [
    'metadata.xml',
    'richData/richValueRel.xml',
    'richData/rdrichvalue.xml',
    'richData/rdrichvaluestructure.xml',
    'richData/rdRichValueTypes.xml',
  ]) {
    assert.ok(links.includes(`Target="${target}"`), target);
    assert.ok(text(parts, '[Content_Types].xml').includes(`PartName="/xl/${target}"`), target);
  }
  assert.doesNotMatch(text(parts, 'xl/metadata.xml'), /XLDAPR|cellMetadata/);
});

test('picture cells and dynamic arrays share the metadata part', async () => {
  const { book, sheet, logo } = setup();
  sheet.getCell('A1').value = { image: { imageId: logo } };
  sheet.getCell('B1').value = { formula: 'A2:A3', shareType: 'array', ref: 'B1', dynamic: true };
  const data = await book.xlsx.writeBuffer();
  const parts = unzipSync(data);
  assert.deepEqual(pictures(parts).found, { 'sheet1!A1': { bytes: png, text: undefined } });
  const metadata = text(parts, 'xl/metadata.xml');
  assert.match(metadata, /<metadataTypes count="2"><metadataType name="XLDAPR"/);
  assert.match(metadata, /<cellMetadata count="1"><bk><rc t="1" v="0"\/>/);
  assert.match(metadata, /<valueMetadata count="1"><bk><rc t="2" v="0"\/>/);
  const copy = (await load(data)).getWorksheet();
  assert.equal(copy.getCell('B1').value.dynamic, true);
  assert.deepEqual(copy.getCell('A1').value, value(0));
});

test('picture cells load again and save again', async () => {
  const { book, sheet, logo, seal } = setup();
  sheet.getCell('A1').value = { image: { imageId: logo, altText: 'Logo\n<&> _x0041_' } };
  sheet.getCell('B2').value = { image: { imageId: seal } };
  sheet.getCell('C3').value = {
    text: { error: '#VALUE!', image: { imageId: seal, altText: 'Linked' } },
    hyperlink: 'https://example.com/',
  };
  sheet.getCell('D4').value = { error: '#VALUE!' };
  sheet.getCell('E5').style = { font: { bold: true } };
  sheet.getCell('E5').value = { image: { imageId: logo } };
  sheet.mergeCells('E5:F6');
  let data = await book.xlsx.writeBuffer();
  for (let round = 0; round < 2; round++) {
    const copy = await load(data),
      got = copy.getWorksheet();
    assert.equal(got.getCell('A1').value.image.altText, 'Logo\n<&> _x0041_');
    assert.deepEqual(bytes(copy, got.getCell('A1').value.image.imageId), png);
    assert.deepEqual(bytes(copy, got.getCell('B2').value.image.imageId), other);
    assert.equal(got.getCell('C3').value.hyperlink, 'https://example.com/');
    assert.equal(got.getCell('C3').value.text.image.altText, 'Linked');
    assert.deepEqual(got.getCell('D4').value, { error: '#VALUE!' });
    assert.deepEqual(got.getCell('F6').value, got.getCell('E5').value);
    assert.equal(got.getCell('E5').font.bold, true);
    data = await copy.xlsx.writeBuffer({ useStyles: round === 0 });
    assert.equal(Object.keys(pictures(unzipSync(data)).found).length, 4);
  }
});

test('the streaming writer writes the same picture cells', async () => {
  const fill = (book) => {
    const logo = book.addImage({ extension: 'png', buffer: png });
    const seal = book.addImage({ extension: 'png', buffer: other });
    const one = book.addWorksheet('One'),
      two = book.addWorksheet('Two');
    one.addRow([{ image: { imageId: logo, altText: 'Logo' } }]).commit();
    two.addRow([{ image: { imageId: seal } }]).commit();
    one.addRow([{ image: { imageId: seal } }, { image: { imageId: logo, altText: 'Logo' } }]);
  };
  const { found, values } = pictures(unzipSync(await streamed(fill)));
  assert.deepEqual(found, {
    'sheet1!A1': { bytes: png, text: 'Logo' },
    'sheet1!A2': { bytes: other, text: undefined },
    'sheet1!B2': { bytes: png, text: 'Logo' },
    'sheet2!A1': { bytes: other, text: undefined },
  });
  assert.equal(values.length, 2);
  const out = new PassThrough();
  out.resume();
  const writer = new stream.xlsx.WorkbookWriter({ stream: out });
  const sheet = writer.addWorksheet();
  assert.throws(() => sheet.addRow([{ image: { imageId: 0 } }]), /Unknown workbook image/);
  writer.abort();
});

test('copies and row edits keep picture cells', async () => {
  const { book, sheet, logo, seal } = setup();
  sheet.getCell('A1').value = 2;
  sheet.getCell('B1').value = { image: { imageId: logo, altText: 'Logo' } };
  sheet.duplicateRow(1, 1, true);
  assert.deepEqual(sheet.getCell('B2').value, value(logo, 'Logo'));
  sheet.spliceRows(1, 0, ['top']);
  assert.deepEqual(sheet.getCell('B3').value, value(logo, 'Logo'));
  sheet.addTable({
    name: 'T',
    ref: 'D1',
    columns: [{ name: 'p' }],
    rows: [[{ image: { imageId: seal, altText: 'In a table' } }]],
  });
  assert.deepEqual(sheet.getCell('D2').value, value(seal, 'In a table'));

  const clone = new Workbook();
  clone.model = book.model;
  assert.deepEqual(clone.getWorksheet().getCell('B3').value, value(logo, 'Logo'));
  clone.getWorksheet().getCell('B3').value.image.altText = 'Changed';
  assert.equal(sheet.getCell('B3').value.image.altText, 'Logo');

  const found = pictures(unzipSync(await clone.xlsx.writeBuffer())).found;
  assert.equal(found['sheet1!B3'].text, 'Changed');
  assert.deepEqual(found['sheet1!D2'], { bytes: other, text: 'In a table' });
  assert.equal(
    await clone.csv.writeBuffer().then((b) => String(b).split('\n')[1]),
    '2,#VALUE!,,#VALUE!',
  );
});

// A program written for ExcelJS copies cells without knowing of the picture.
test('a loaded picture never becomes another one in a different workbook', async () => {
  const { book, sheet, seal } = setup();
  sheet.getCell('A1').value = { image: { imageId: seal, altText: 'Seal' } };
  sheet.getCell('A2').value = { text: value(seal), hyperlink: 'https://example.org/' };
  const from = (await load(await book.xlsx.writeBuffer())).getWorksheet();
  const { imageId } = from.getCell('A1').value.image;
  assert.deepEqual(bytes(from.workbook, imageId), other);
  const plain = { error: '#VALUE!' };
  const link = { text: plain, hyperlink: 'https://example.org/' };

  const copies = {
    values: (to) => from.eachRow((row) => to.addRow(row.values)),
    cells: (to) => {
      for (const at of ['A1', 'A2']) to.getCell(at).value = { ...from.getCell(at).value };
    },
    columns: (to) => (to.getColumn(1).values = from.getColumn(1).values),
    model: (to) => (to.model = from.model),
  };
  const targets = {
    empty: () => new Workbook(),
    'own logo': () => {
      const target = new Workbook();
      for (let id = 0; id <= imageId; id++) target.addImage({ extension: 'png', buffer: png });
      return target;
    },
  };
  for (const [name, copy] of Object.entries(copies))
    for (const [target, create] of Object.entries(targets)) {
      const to = create().addWorksheet('Copy');
      copy(to);
      assert.deepEqual(to.getCell('A1').value, plain, `${name} ${target}`);
      assert.deepEqual(to.getCell('A2').value, link, `${name} ${target}`);
      const parts = unzipSync(await to.workbook.xlsx.writeBuffer());
      assert.equal(parts['xl/richData/richValueRel.xml'], undefined);
    }
  const written = unzipSync(await streamed((to) => copies.values(to.addWorksheet('Copy'))));
  assert.match(text(written, 'xl/worksheets/sheet1.xml'), /<c r="A1" t="e"><v>#VALUE!<\/v>/);

  // With the same pictures under the same IDs, nothing is lost.
  for (const [name, copy] of Object.entries(copies)) {
    const shared = new Workbook();
    shared.media = from.workbook.media;
    const equal = new Workbook();
    for (const { extension, buffer } of from.workbook.media)
      equal.addImage({ extension, buffer: Buffer.from(buffer) });
    for (const target of [shared, equal]) {
      const to = target.addWorksheet('Copy');
      copy(to);
      const { found } = pictures(unzipSync(await target.xlsx.writeBuffer()));
      assert.deepEqual(found['sheet1!A1'], { bytes: other, text: 'Seal' }, name);
    }
  }
  assert.deepEqual(from.getCell('A1').value, value(imageId, 'Seal'));
});

test('a loaded picture value can select another picture', async () => {
  const { book, sheet, logo } = setup();
  sheet.getCell('A1').value = { image: { imageId: logo } };
  const loaded = await load(await book.xlsx.writeBuffer());
  const cell = loaded.getWorksheet().getCell('A1');
  const added = loaded.addImage({ extension: 'png', buffer: other });
  cell.value.image.imageId = added;
  // A template can also get new bytes for a picture that it already shows.
  const twin = loaded.getWorksheet().getCell('B1');
  twin.value = cell.value;
  loaded.media[added] = { ...loaded.media[added], buffer: png };
  const { found } = pictures(unzipSync(await loaded.xlsx.writeBuffer()));
  assert.deepEqual(found['sheet1!A1'].bytes, png);
  assert.deepEqual(found['sheet1!B1'].bytes, png);
});

test('an edited picture value is checked again', async () => {
  const { book, sheet, logo } = setup();
  const cell = sheet.getCell('A1');
  cell.value = { image: { imageId: logo } };
  cell.value.image.imageId = 9;
  await assert.rejects(book.xlsx.writeBuffer(), /Unknown workbook image/);
  cell.value.image.imageId = logo;
  cell.value.image.altText = 'Set later';
  const found = pictures(unzipSync(await book.xlsx.writeBuffer())).found;
  assert.equal(found['sheet1!A1'].text, 'Set later');
});

test('other or damaged rich data reads as the plain error', async () => {
  const { book, sheet, logo } = setup();
  sheet.getCell('A1').value = { image: { imageId: logo, altText: 'Logo' } };
  const original = unzipSync(await book.xlsx.writeBuffer());
  const plain = { error: '#VALUE!' };
  const rich = 'xl/richData/';
  for (const [path, change] of [
    [rich + 'rdrichvaluestructure.xml', (x) => x.replace('_localImage', '_webimage')],
    [rich + 'rdrichvaluestructure.xml', () => '<rvStructures'],
    [rich + 'rdrichvaluestructure.xml', (x) => x.replace('_rvRel:LocalImageIdentifier', 'n')],
    [rich + 'rdrichvalue.xml', () => '<rvData'],
    [rich + 'rdrichvalue.xml', (x) => x.replace('<v>0</v>', '<v>5</v>')],
    [rich + 'rdrichvalue.xml', (x) => x.replace('s="0"', 's="3"')],
    [rich + 'richValueRel.xml', () => '<richValueRels'],
    [rich + 'richValueRel.xml', (x) => x.replace('rId1', 'rId9')],
    [rich + '_rels/richValueRel.xml.rels', () => '<Relationships'],
    [rich + '_rels/richValueRel.xml.rels', () => '<other/>'],
    [rich + '_rels/richValueRel.xml.rels', (x) => x.replace('image1', 'missing')],
    ['xl/metadata.xml', () => '<metadata'],
    ['xl/metadata.xml', (x) => x.replaceAll('XLRICHVALUE', 'XLMDX')],
    ['xl/metadata.xml', (x) => x.replace('<xlrd:rvb i="0"/>', '<xlrd:rvb i="8"/>')],
    ['xl/worksheets/sheet1.xml', (x) => x.replace('vm="1"', 'vm="2"')],
    [rich + 'rdrichvalue.xml', null],
    [rich + 'richValueRel.xml', null],
  ]) {
    const parts = { ...original };
    if (change) {
      const next = change(text(parts, path));
      assert.notEqual(next, text(parts, path), path);
      parts[path] = strToU8(next);
    } else delete parts[path];
    const copy = await load(zipSync(parts));
    assert.deepEqual(copy.getWorksheet().getCell('A1').value, plain, path);
  }
  // Text that no cell can hold costs only the text.
  const long = { ...original };
  long[rich + 'rdrichvalue.xml'] = strToU8(
    text(original, rich + 'rdrichvalue.xml').replace('Logo', 'x'.repeat(40_000)),
  );
  const copy = await load(zipSync(long));
  assert.deepEqual(copy.getWorksheet().getCell('A1').value, value(0));
});

test('the streaming reader gives the plain error', async () => {
  const { book, sheet, logo } = setup();
  sheet.getCell('A1').value = { image: { imageId: logo } };
  const data = await book.xlsx.writeBuffer();
  const { Readable } = await import('node:stream');
  const reader = new stream.xlsx.WorkbookReader(Readable.from([data]));
  const rows = [];
  for await (const worksheet of reader) for await (const row of worksheet) rows.push(row.values);
  assert.deepEqual(rows, [[, { error: '#VALUE!' }]]);
});

test('a workbook without picture cells has no rich data', async () => {
  const { book, sheet } = setup();
  sheet.getCell('A1').value = { error: '#VALUE!' };
  const parts = unzipSync(await book.xlsx.writeBuffer());
  assert.equal(parts['xl/metadata.xml'], undefined);
  assert.ok(!Object.keys(parts).some((path) => path.includes('richData')));
});

test('sorting rows moves picture cells and an encrypted file keeps them', async () => {
  const { book, sheet, logo, seal } = setup();
  sheet.addRows([
    ['b', { image: { imageId: logo } }],
    ['a', { image: { imageId: seal, altText: 'Seal' } }],
    ['c', 1],
  ]);
  sheet.sortRows('A1:B3', 'A');
  const expected = [value(seal, 'Seal'), value(logo), 1];
  const column = (ws) => [1, 2, 3].map((row) => ws.getCell(row, 2).value);
  assert.deepEqual(column(sheet), expected);
  // Pictures sort among the errors, after numbers.
  sheet.sortRows('A1:B3', 'B');
  assert.deepEqual(column(sheet), [1, value(seal, 'Seal'), value(logo)]);
  sheet.sortRows('A1:B3', 'A');
  const data = await book.xlsx.writeBuffer({ password: 'secret' });
  const copy = await new Workbook().xlsx.load(data, { password: 'secret' });
  assert.deepEqual(column(copy.getWorksheet()), expected);
  assert.deepEqual(bytes(copy, 1), other);
});
