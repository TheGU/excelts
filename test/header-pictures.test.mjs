import test from 'node:test';
import assert from 'node:assert/strict';
import { PassThrough } from 'node:stream';
import { Workbook, stream } from '@thegu/excelts';
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';

const png = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=',
  'base64',
);
const other = Buffer.from([...png, 0]);
const text = (parts, path) => strFromU8(parts[path] ?? new Uint8Array());
const load = (data) => new Workbook().xlsx.load(data);
const picture = (imageId, width = 120, height = 40) => ({ imageId, width, height });

function setup() {
  const book = new Workbook(),
    sheet = book.addWorksheet('One'),
    logo = book.addImage({ extension: 'png', buffer: png }),
    seal = book.addImage({ extension: 'png', buffer: other });
  return { book, sheet, logo, seal };
}
function filled() {
  const made = setup(),
    { sheet, logo, seal } = made;
  sheet.getCell('A1').value = 'x';
  sheet.headerFooter = {
    differentFirst: true,
    differentOddEven: true,
    oddHeader: '&L&G&CReport&R&G',
    oddFooter: '&C&"Arial,&G Bold"&G page &P',
    evenHeader: '&G',
    firstFooter: '&R&&L&G',
    pictures: {
      oddHeader: { left: { ...picture(logo), altText: 'Logo <&>' }, right: picture(seal, 16, 16) },
      oddFooter: { center: picture(logo, 23, 517) },
      evenHeader: { center: picture(seal) },
      firstFooter: { right: picture(logo) },
    },
  };
  return made;
}

test('header pictures are written as Excel stores them', async () => {
  const { book } = filled();
  const parts = unzipSync(await book.xlsx.writeBuffer());
  const sheet = text(parts, 'xl/worksheets/sheet1.xml');
  const [, id] = /<\/headerFooter><legacyDrawingHF r:id="(\w+)"\/>/.exec(sheet);
  const rels = text(parts, 'xl/worksheets/_rels/sheet1.xml.rels');
  assert.ok(rels.includes(`Id="${id}"`) && rels.includes('relationships/vmlDrawing'), rels);
  const vml = text(parts, 'xl/drawings/vmlDrawingHF1.vml');
  assert.deepEqual(
    [...vml.matchAll(/<v:shape id="(\w+)" o:spid="_x0000_s(\d+)"/g)].map((m) => [m[1], +m[2]]),
    [
      ['LH', 1025],
      ['RH', 1026],
      ['CF', 1027],
      ['CHEVEN', 1028],
      ['RFFIRST', 1029],
    ],
  );
  assert.match(vml, /width:90pt;height:30pt;z-index:1" alt="Logo &lt;&amp;&gt;"/);
  assert.match(vml, /width:17.25pt;height:387.75pt/);
  const links = text(parts, 'xl/drawings/_rels/vmlDrawingHF1.vml.rels');
  assert.equal(links.match(/<Relationship /g).length, 2);
  assert.match(links, /Target="..\/media\/image1.png"/);
  assert.match(text(parts, '[Content_Types].xml'), /Extension="vml"/);
});

test('header pictures load again', async () => {
  const { book, sheet } = filled();
  const copy = await load(await book.xlsx.writeBuffer());
  const got = copy.getWorksheet().headerFooter;
  assert.deepEqual(got.pictures, sheet.headerFooter.pictures);
  assert.equal(got.oddHeader, sheet.headerFooter.oddHeader);
  assert.deepEqual(Buffer.from(copy.getImage(1).buffer), other);
});

// Excel does the same when the code is removed from the text. A program written for ExcelJS
// changes the text of a loaded header without knowing of the picture.
test('a picture without &G in its section is left out', async () => {
  for (const [header, section] of [
    ['&Ltext', 'left'],
    ['&C&G', 'left'],
    ['&L&&G', 'left'],
    ['&L&"Font,&G"x', 'left'],
    [null, 'left'],
    ['&G', 'right'],
  ]) {
    const { book, sheet, logo } = setup();
    sheet.headerFooter.evenHeader = header;
    sheet.headerFooter.pictures = { evenHeader: { [section]: picture(logo) } };
    const parts = unzipSync(await book.xlsx.writeBuffer());
    assert.equal(parts['xl/drawings/vmlDrawingHF1.vml'], undefined, `${header} ${section}`);
    assert.doesNotMatch(text(parts, 'xl/worksheets/sheet1.xml'), /legacyDrawingHF/);
  }
  const loaded = await load(await filled().book.xlsx.writeBuffer());
  const { headerFooter } = loaded.getWorksheet();
  headerFooter.oddHeader = '&CNew title';
  headerFooter.oddFooter = '&LPage &P&C&G';
  const again = (await load(await loaded.xlsx.writeBuffer())).getWorksheet().headerFooter;
  assert.equal(again.oddHeader, '&CNew title');
  assert.deepEqual(Object.keys(again.pictures), ['oddFooter', 'evenHeader', 'firstFooter']);
  const { book, sheet } = setup();
  sheet.headerFooter.oddHeader = '&L&G';
  const parts = unzipSync(await book.xlsx.writeBuffer());
  assert.doesNotMatch(text(parts, 'xl/worksheets/sheet1.xml'), /legacyDrawingHF/);
});

test('a loaded header picture never becomes another one in a different workbook', async () => {
  const { book, sheet, seal } = setup();
  sheet.headerFooter = { oddHeader: '&L&G', pictures: { oddHeader: { left: picture(seal) } } };
  const from = (await load(await book.xlsx.writeBuffer())).getWorksheet();
  const { imageId } = from.headerFooter.pictures.oddHeader.left;
  assert.deepEqual(Buffer.from(from.workbook.getImage(imageId).buffer), other);
  const copies = {
    option: (to) => to.addWorksheet('Copy', { headerFooter: { ...from.headerFooter } }),
    assigned: (to) => (to.addWorksheet('Copy').headerFooter = from.headerFooter),
    model: (to) => (to.addWorksheet('Copy').model = from.model),
  };
  for (const [name, copy] of Object.entries(copies)) {
    const empty = new Workbook();
    const own = new Workbook();
    for (let id = 0; id <= imageId; id++) own.addImage({ extension: 'png', buffer: png });
    for (const to of [empty, own]) {
      copy(to);
      assert.equal(to.model.worksheets[0].headerFooter.pictures, undefined, name);
      const parts = unzipSync(await to.xlsx.writeBuffer());
      assert.match(text(parts, 'xl/worksheets/sheet1.xml'), /<oddHeader>&amp;L&amp;G</, name);
      assert.equal(parts[vml], undefined, name);
    }
    const same = new Workbook();
    same.media = from.workbook.media;
    copy(same);
    const loaded = await load(await same.xlsx.writeBuffer());
    assert.deepEqual(
      loaded.getWorksheet().headerFooter.pictures.oddHeader.left,
      picture(imageId),
      name,
    );
  }
  assert.equal(from.headerFooter.pictures.oddHeader.left.imageId, imageId);
});

// Each search over all splits of the digits took minutes for a file of a few kilobytes.
test('a long number in a picture size takes no longer than its length', async () => {
  const started = performance.now();
  const digits = '1'.repeat(100_000);
  const got = await changed((parts, edit) => edit(vml, 'width:90pt', `width:${digits}!`));
  assert.equal(got.pictures, undefined);
  assert.ok(performance.now() - started < 5000);
});

test('wrong settings are rejected when the sheet is captured', async () => {
  const bad = [
    [{ oddHeader: { left: picture(7) } }, RangeError],
    [{ oddHeader: { left: picture('0') } }, TypeError],
    [{ oddHeader: { left: picture(0, 0, 1) } }, RangeError],
    [{ oddHeader: { left: picture(0, 1, NaN) } }, RangeError],
    [{ oddHeader: { left: picture(0, '1') } }, TypeError],
    [{ oddHeader: { left: { imageId: 0, width: 1 } } }, TypeError],
    [{ oddHeader: { left: { ...picture(0), altText: 3 } } }, TypeError],
    [{ oddHeader: { middle: picture(0) } }, RangeError],
    [{ header: { left: picture(0) } }, RangeError],
    [{ oddHeader: 'x' }, TypeError],
    ['x', TypeError],
  ];
  for (const [pictures, error] of bad) {
    const { book, sheet } = setup();
    sheet.headerFooter = { oddHeader: '&L&G', pictures };
    await assert.rejects(book.xlsx.writeBuffer(), error, JSON.stringify(pictures));
    assert.throws(() => sheet.model, error, JSON.stringify(pictures));
    assert.throws(() => book.model, error);
  }
  const { book, sheet } = setup();
  sheet.headerFooter.pictures = { oddHeader: { left: null }, oddFooter: undefined };
  assert.equal('pictures' in sheet.model.headerFooter, false);
  await book.xlsx.writeBuffer();
});

test('models copy header pictures', () => {
  const { book, sheet } = filled();
  const copy = new Workbook();
  copy.model = book.model;
  assert.deepEqual(copy.getWorksheet().headerFooter.pictures, sheet.headerFooter.pictures);
  copy.getWorksheet().headerFooter.pictures.oddHeader.left.width = 1;
  assert.equal(sheet.headerFooter.pictures.oddHeader.left.width, 120);
  const single = setup();
  single.sheet.model = sheet.model;
  assert.deepEqual(single.sheet.headerFooter.pictures, sheet.headerFooter.pictures);
  const empty = new Workbook().addWorksheet('Two');
  assert.throws(() => (empty.model = sheet.model), RangeError);
});

test('several sheets, notes, cell pictures and removal keep ids apart', async () => {
  const { book, sheet, logo } = setup();
  const add = (s) => {
    s.getCell('A1').note = 'n';
    s.addImage(logo, 'B2:C3');
    s.headerFooter.oddHeader = '&G';
    s.headerFooter.pictures = { oddHeader: { center: picture(logo) } };
  };
  add(sheet);
  add(book.addWorksheet('Two'));
  add(book.addWorksheet('Three'));
  book.removeWorksheet('Two');
  const data = await book.xlsx.writeBuffer();
  const parts = unzipSync(data);
  assert.equal(Object.keys(parts).filter((p) => p.startsWith('xl/media/')).length, 2);
  const vmls = Object.keys(parts).filter((p) => p.endsWith('.vml'));
  assert.equal(vmls.length, 4);
  const blocks = vmls.map((p) => /idmap v:ext="edit" data="([^"]*)"/.exec(text(parts, p))[1]);
  assert.deepEqual([...blocks].sort(), ['1', '2', '3', '4']);
  const copy = await load(data);
  for (const s of copy.worksheets) {
    assert.equal(s.getCell('A1').note, 'n');
    assert.equal(s.getImages().length, 1);
    assert.equal(s.headerFooter.pictures.oddHeader.center.imageId, s.getImages()[0].imageId);
  }
});

test('the streaming writer saves header pictures beside notes', async () => {
  const out = new PassThrough(),
    chunks = [];
  out.on('data', (chunk) => chunks.push(chunk));
  const book = new stream.xlsx.WorkbookWriter({ stream: out });
  const logo = book.addImage({ extension: 'png', buffer: png });
  for (const name of ['One', 'Two']) {
    const sheet = book.addWorksheet(name);
    sheet.getCell('A1').note = 'n';
    sheet.getRow(1).commit();
    sheet.headerFooter.oddFooter = '&R&G';
    sheet.headerFooter.pictures = { oddFooter: { right: picture(logo) } };
    sheet.commit();
    sheet.headerFooter.pictures = undefined;
  }
  await book.commit();
  const data = Buffer.concat(chunks);
  for (const s of (await load(data)).worksheets) {
    assert.equal(s.getCell('A1').note, 'n');
    assert.deepEqual(s.headerFooter.pictures, { oddFooter: { right: picture(0) } });
  }
});

test('the streaming writer checks header pictures at the sheet commit', async () => {
  const book = new stream.xlsx.WorkbookWriter({ stream: new PassThrough() });
  const sheet = book.addWorksheet('One');
  sheet.headerFooter.pictures = { oddHeader: { left: picture(3) } };
  assert.throws(() => sheet.commit(), RangeError);
  book.abort();
});

async function changed(edit) {
  const { book, sheet, logo } = setup();
  sheet.headerFooter.oddHeader = '&L&G&CReport';
  sheet.headerFooter.pictures = { oddHeader: { left: picture(logo) } };
  const parts = unzipSync(await book.xlsx.writeBuffer());
  edit(parts, (path, from, to) => {
    const value = text(parts, path);
    assert.ok(value.includes(from), from);
    parts[path] = strToU8(value.replace(from, to));
  });
  return (await load(zipSync(parts))).getWorksheet().headerFooter;
}
const vml = 'xl/drawings/vmlDrawingHF1.vml',
  links = 'xl/drawings/_rels/vmlDrawingHF1.vml.rels';

test('sizes are read in every unit', async () => {
  for (const [style, width] of [
    ['width:90pt', 120],
    ['width:120px', 120],
    ['width:120', 120],
    ['width:1.25in', 120],
    ['width:2.54cm', 96],
    ['width:25.4mm', 96],
    ['WIDTH : 90PT', 120],
  ]) {
    const got = await changed((parts, edit) => edit(vml, 'width:90pt', style));
    assert.equal(got.pictures.oddHeader.left.width, width, style);
  }
});

test('a broken or useless picture is dropped and the text stays', async () => {
  const cases = {
    'missing part': (parts) => delete parts[vml],
    'broken part': (parts) => (parts[vml] = strToU8('<xml')),
    'missing relationships': (parts) => delete parts[links],
    'broken relationships': (parts) => (parts[links] = strToU8('<Relationships')),
    'missing media': (parts) => delete parts['xl/media/image1.png'],
    'unknown relationship': (parts, edit) => edit(vml, 'o:relid="rId1"', 'o:relid="rId9"'),
    'unknown section': (parts, edit) => edit(vml, 'id="LH"', 'id="XX"'),
    'no &G': (parts, edit) => edit(vml, 'id="LH"', 'id="RH"'),
    'zero size': (parts, edit) => edit(vml, 'width:90pt', 'width:0pt'),
    'odd unit': (parts, edit) => edit(vml, 'width:90pt', 'width:9em'),
  };
  for (const [name, damage] of Object.entries(cases)) {
    const got = await changed(damage);
    assert.equal(got.oddHeader, '&L&G&CReport', name);
    assert.equal(got.pictures, undefined, name);
  }
});
