import assert from 'node:assert/strict';
import { test } from 'node:test';
import { Workbook } from '@thegu/excelts';
import {
  anchor,
  chart,
  chartFrame,
  connector,
  drawingFile,
  group,
  picture,
  pivotFile,
  resave,
  saved,
  shape,
  smartArt,
  smartArtFrame,
  smartArtLinks,
} from './kept-fixture.mjs';

/** A sheet with a chart that has an embedded workbook, a group with a picture, and SmartArt. */
const everything = () =>
  drawingFile({
    anchors:
      anchor(chartFrame(1, 'c')) +
      anchor(picture(2, 'one'), 6) +
      anchor(group(3, picture(4, 'one') + shape(5, 'label')), 12) +
      anchor(connector(6, 5, 1), 18) +
      anchor(smartArtFrame(7, ['a1', 'a2', 'a3', 'a4']), 24),
    links: [
      ['c', 'chart', 'chart1'],
      ['one', 'image', '../media/image1.png'],
      ...smartArtLinks(1, 'a'),
    ],
    parts: {
      chart1: chart('Sales', '<c:externalData r:id="book"/>'),
      'embeddings/book.xlsx': Uint8Array.of(80, 75, 3, 4),
      ...smartArt(1, 'a5'),
    },
    below: { chart1: [['book', 'package', 'embeddings/book.xlsx']] },
  });
const drawing = 'xl/drawings/drawing1.xml';
const withoutProperties = ({ 'docProps/core.xml': _, ...text }) => text;

for (const [name, file] of [
  ['drawings', everything],
  ['pivot tables', pivotFile],
])
  test(`a workbook model keeps ${name}`, async () => {
    const { book, text } = await resave(await file());
    const { model } = book;
    const held = model.worksheets.filter((sheet) => sheet.preserved);
    assert.equal(held.length, name === 'drawings' ? 1 : 2);
    assert.ok(!('preserved' in model.worksheets.find((sheet) => !sheet.preserved)));
    for (const copy of [model, structuredClone(model), { ...model, worksheets: book.worksheets }]) {
      const clone = new Workbook();
      clone.model = copy;
      assert.deepEqual(withoutProperties((await saved(clone)).text), withoutProperties(text));
    }
  });

test('a model shares what the sheets share, and nothing with the workbook', async () => {
  const { book, text } = await resave(await pivotFile());
  const { model } = book;
  const cache = (sheet) => sheet.preserved.pivotTables[0].relationships[0].target;
  assert.equal(cache(model.worksheets[1]), cache(model.worksheets[2]));
  assert.notEqual(cache(model.worksheets[1]), cache(book.model.worksheets[1]));
  model.worksheets[1].preserved.pivotTables.length = 0;
  assert.deepEqual((await saved(book)).text, text);

  const { book: drawn, files } = await resave(await everything());
  const [first] = drawn.model.worksheets;
  const part = first.preserved.drawings[0].relationships[0].target;
  part.relationships[0].target.content.fill(0);
  assert.deepEqual(
    (await saved(drawn)).files['xl/embeddings/workbook1.xlsx'],
    files['xl/embeddings/workbook1.xlsx'],
  );
});

test('a worksheet model takes its drawings and pivot tables to another sheet', async () => {
  const { book, text } = await resave(await everything());
  const [source] = book.worksheets;
  const target = book.addWorksheet('Copy');
  target.model = { ...source.model, name: 'Copy' };
  const copied = (await saved(book)).text;
  const plain = (xml) => xml.replace(/rId\d+/g, 'rId').replace(/ relId="\w+"/, '');
  assert.equal(plain(copied['xl/drawings/drawing3.xml']), plain(text[drawing]));
  assert.equal(target.getImages().length, 2);
  // An assignment without this content removes it.
  const { preserved, ...rest } = target.model;
  assert.equal(preserved.drawings.length, 4);
  target.model = rest;
  const after = (await saved(book)).text;
  assert.equal(after['xl/drawings/drawing3.xml'].match(/<xdr:pic>/g).length, 2);
  assert.doesNotMatch(after['xl/drawings/drawing3.xml'], /grpSp|graphicFrame/);

  const pivots = (await resave(await pivotFile())).book;
  const sheet = pivots.addWorksheet('Third');
  sheet.model = { ...pivots.getWorksheet('First').model, name: 'Third' };
  const { text: both } = await saved(pivots);
  assert.match(
    both['xl/workbook.xml'],
    /<pivotCaches><pivotCache cacheId="7" r:id="\w+"\/><pivotCache cacheId="8" r:id="\w+"\/><\/pivotCaches>/,
  );
  assert.match(both['xl/pivotTables/pivotTable3.xml'], / cacheId="8"/);
});

test('a removed picture takes its group along', async () => {
  const { book } = await resave(await everything());
  const [sheet] = book.worksheets;
  const { media, ...model } = sheet.model;
  sheet.model = { ...model, media: media.slice(0, 1) };
  const { text } = await saved(book);
  assert.doesNotMatch(text[drawing], /grpSp/);
  assert.equal(text[drawing].match(/<xdr:pic>/g).length, 1);
  assert.match(text[drawing], /graphicFrame.*Picture 1.*cxnSp/);
});

test('kept content can be null, and wrong content changes nothing', async () => {
  const { book, text } = await resave(await everything());
  const [sheet] = book.worksheets;
  for (const preserved of [null, undefined, {}, { drawings: null, pivotTables: null }]) {
    const copy = new Workbook();
    copy.model = {
      ...book.model,
      worksheets: [{ ...sheet.model, preserved }],
    };
    assert.doesNotMatch((await saved(copy)).text[drawing], /graphicFrame/);
  }
  const edits = {
    'no object': () => 'text',
    'no list': () => ({ drawings: {} }),
    'no drawing': () => ({ drawings: [null] }),
    index: ({ drawings: [item] }) => void (item.index = -1),
    'no markup': ({ drawings: [item] }) => void (item.xml = '<a/>'),
    'other markup': ({ drawings: [item] }) => void item.xml.push(1),
    'control characters': ({ drawings: [item] }) => void item.xml.push('\0'),
    'half a character': ({ drawings: [item] }) => void item.xml.push('\ud800'),
    'unknown slot': ({ drawings: [item] }) => void item.xml.push({ slot: 'other', attribute: 'a' }),
    'attribute name': ({ drawings: [item] }) =>
      void (item.xml.find(({ slot }) => slot === 'relationship').attribute = 'a="" b'),
    'missing relationship': ({ drawings: [item] }) => void (item.relationships = []),
    'repeated relationship': ({ drawings: [item] }) =>
      void item.relationships.push(item.relationships[0]),
    'relationship ID': ({ drawings: [item] }) => void (item.relationships[0].id = 5),
    corner: ({ drawings: [item] }) =>
      void (item.xml.find(({ slot }) => slot === 'corner').nativeCol = 0.5),
    'corner name': ({ drawings: [item] }) =>
      void (item.xml.find(({ slot }) => slot === 'corner').element = 'x'),
    'corner prefix': ({ drawings: [item] }) =>
      void (item.xml.find(({ slot }) => slot === 'corner').prefix = 'a b'),
    'shape ID': ({ drawings: [item] }) => void (item.shapeIds = ['1']),
    'unknown kind': ({ drawings: [item] }) =>
      void (item.relationships[0].target.kind = 'constructor'),
    'kind of another place': ({ drawings: [item] }) =>
      void (item.relationships[0].target.kind = 'chartStyle'),
    'bytes for markup': ({ drawings: [item] }) =>
      void (item.relationships[0].target.content = new Uint8Array(1)),
    'other version': ({ drawings: [item] }) =>
      void (item.relationships[0].target.excel2007 = false),
    cycle: ({ drawings: [item] }) => {
      const { target } = item.relationships[0];
      target.relationships.push({
        id: 'x',
        target: {
          kind: 'chartUserShapes',
          content: ['<a/>'],
          relationships: [{ id: 'y', target }],
        },
      });
    },
    'image ID': ({ drawings }) => void (drawings[1].relationships[0].target.imageId = 7),
    'picture of a group': ({ drawings }) => void (drawings[1].pictures[0].imageId = 7),
    'old target': ({ drawings: [item] }) =>
      void (item.relationships[0].target = { link: '../a.xml', external: false }),
    'no drawn copy': ({ drawings }) => void drawings[3].relationships.splice(4, 1),
    'pivot table as text': () => ({ pivotTables: ['x'] }),
    'pivot table without a cache': () => ({
      pivotTables: [{ kind: 'pivotTable', content: ['<a/>'], relationships: [] }],
    }),
    'other table': () => ({
      pivotTables: [{ kind: 'chart', content: ['<a/>'], relationships: [] }],
    }),
  };
  for (const [name, edit] of Object.entries(edits)) {
    const model = sheet.model;
    model.preserved = edit(model.preserved) ?? model.preserved;
    assert.throws(
      () => (sheet.model = model),
      (error) => /^(Type|Range)Error$/.test(error.name) && error.message.length < 60,
      name,
    );
    assert.throws(
      () => (new Workbook().model = { ...book.model, worksheets: [model] }),
      Error,
      name,
    );
  }
  assert.deepEqual((await saved(book)).text, text);
});
