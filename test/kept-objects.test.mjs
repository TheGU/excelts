import assert from 'node:assert/strict';
import { test } from 'node:test';
import { Workbook } from '@thegu/excelts';
import {
  anchor,
  chartFrame,
  chart,
  compatibility,
  connector,
  drawingFile,
  frame,
  group,
  picture,
  png,
  resave,
  saved,
  shape,
  smartArt,
  smartArtFrame,
  smartArtLinks,
} from './kept-fixture.mjs';

const drawing = 'xl/drawings/drawing1.xml';
const drawingRels = 'xl/drawings/_rels/drawing1.xml.rels';
const names = (text) => [...text.matchAll(/ name="([A-Z]\w+ \d+)"/g)].map(([, name]) => name);
const target = (text, id) => new RegExp(`Id="${id}"[^>]*Target="([^"]*)"`).exec(text)?.[1];

test('SmartArt keeps its parts, and its data finds the drawn copy', async () => {
  const ids = (prefix) => [1, 2, 3, 4].map((n) => prefix + n);
  const source = { ...smartArt(1, 'a5', 'First'), ...smartArt(2, 'b5', 'Second') };
  const bytes = await drawingFile({
    anchors:
      anchor(picture(1, 'photo')) +
      anchor(smartArtFrame(5, ids('b')), 6) +
      anchor(smartArtFrame(6, ids('a')), 12) +
      // The same object twice needs its data twice, because the IDs differ.
      anchor(smartArtFrame(7, ids('a')), 18),
    links: [
      ...smartArtLinks(1, 'a'),
      ...smartArtLinks(2, 'b'),
      ['photo', 'image', '../media/image1.png'],
    ],
    parts: source,
  });
  const { text } = await resave(bytes);
  const frames = [
    ...text[drawing].matchAll(/r:dm="(\w+)" r:lo="(\w+)" r:qs="(\w+)" r:cs="(\w+)"/g),
  ];
  assert.equal(frames.length, 3);
  for (const [i, [, dm, lo, qs, cs]] of frames.entries()) {
    const word = i ? 'First' : 'Second';
    const data = text[target(text[drawingRels], dm).replace('..', 'xl')];
    assert.ok(data.includes(`<a:t>${word}</a:t>`));
    const drawn = target(text[drawingRels], / relId="(\w+)"/.exec(data)[1]);
    assert.match(drawn, /^\.\.\/diagrams\/drawing\d\.xml$/);
    assert.ok(text[drawn.replace('..', 'xl')].includes(`<a:t>${word}</a:t>`));
    assert.match(target(text[drawingRels], lo), /diagrams\/layout\d/);
    assert.match(target(text[drawingRels], qs), /diagrams\/quickStyle\d/);
    assert.match(target(text[drawingRels], cs), /diagrams\/colors\d/);
  }
  const types = text['[Content_Types].xml'];
  assert.match(types, /"\/xl\/diagrams\/quickStyle1\.xml" ContentType="[^"]*diagramStyle\+xml"/);
  assert.match(
    types,
    /"\/xl\/diagrams\/drawing1\.xml" ContentType="application\/vnd\.ms-office\.drawingml\.diagramDrawing\+xml"/,
  );
});

test('SmartArt without its drawn copy or with a wrong one is left out', async () => {
  const ids = ['a1', 'a2', 'a3', 'a4'];
  const anchors = anchor(smartArtFrame(5, ids)) + anchor(shape(9, 'next'), 9);
  for (const drawn of ['none', 'a1', 'a2']) {
    const { text } = await resave(
      await drawingFile({ anchors, links: smartArtLinks(1, 'a'), parts: smartArt(1, drawn) }),
    );
    assert.deepEqual(names(text[drawing]), ['Shape 9'], drawn);
    assert.ok(!Object.keys(text).some((name) => name.includes('diagrams')), drawn);
  }
});

test('a chart in alternate content keeps both alternatives', async () => {
  const chartex = 'http://schemas.microsoft.com/office/drawing/2014/chartex';
  const plot = `<cx:chartSpace xmlns:cx="${chartex}"><cx:chart><cx:plotArea/></cx:chart></cx:chartSpace>`;
  const both = (choice, fallback) =>
    `<mc:AlternateContent xmlns:mc="${compatibility}"><mc:Choice xmlns:cx1="http://schemas.microsoft.com/office/drawing/2015/9/8/chartex" Requires="cx1">${choice}</mc:Choice><mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent>`;
  const graphic = (id) =>
    frame(
      id,
      `<cx:chart xmlns:cx="${chartex}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="x"/>`,
      chartex,
    );
  const inside = anchor(both(graphic(2), shape(2, 'fallback')));
  const outside = both(anchor(graphic(3), 9), anchor(shape(3, 'fallback'), 9));
  const { text } = await resave(
    await drawingFile({
      anchors: inside + outside,
      links: [['x', 'chartEx', 'chartEx1']],
      parts: { chartEx1: plot },
    }),
  );
  assert.ok(text[drawing].endsWith((inside + outside).replaceAll('"x"', '"rId1"') + '</xdr:wsDr>'));
  assert.ok(text['xl/charts/chartEx1.xml'].endsWith(plot));
  assert.match(
    text[drawingRels],
    /Type="http:\/\/schemas\.microsoft\.com\/office\/2014\/relationships\/chartEx"/,
  );
  assert.match(
    text['[Content_Types].xml'],
    /"\/xl\/charts\/chartEx1\.xml" ContentType="application\/vnd\.ms-office\.chartex\+xml"/,
  );
});

const grouped = () =>
  drawingFile({
    anchors:
      anchor(picture(1, 'one')) +
      anchor(group(2, picture(3, 'one') + shape(4, 'label') + picture(5, 'two')) + '', 6) +
      anchor(connector(6, 4, 1), 12) +
      anchor(picture(7, 'two'), 18),
    links: [
      ['one', 'image', '../media/image1.png'],
      ['two', 'image', '../media/image2.png'],
    ],
    parts: { 'media/image2.png': Uint8Array.of(...png(), 0) },
  });

test('a group stands for the picture that it holds', async () => {
  const { book, text } = await resave(await grouped());
  const sheet = book.getWorksheet('Data');
  assert.deepEqual(
    sheet.getImages().map(({ imageId, range }) => [imageId, range.tl.nativeCol]),
    [
      [0, 1],
      [1, 6],
      [1, 18],
    ],
  );
  const before = names(text[drawing]);
  assert.deepEqual(before, [
    'Picture 1',
    'Group 2',
    'Photo 3',
    'Shape 4',
    'Photo 5',
    'Connector 6',
    'Picture 2',
  ]);
  // Pictures avoid the IDs of the group and those that the connector names.
  const ids = [...text[drawing].matchAll(/ id="(\d+)" name="Picture/g)].map(([, id]) => id);
  assert.deepEqual(ids, ['7', '8']);
  // Loading again gives the same.
  const again = await resave((await saved(book)).bytes);
  assert.deepEqual(names(again.text[drawing]), before);
  assert.equal(again.book.getWorksheet('Data').getImages().length, 3);
  // Any other picture can change without an effect on the group.
  sheet.getImages()[0].range.tl.nativeRow = 0;
  sheet.addImage(0, 'A1:B2');
  assert.deepEqual(names((await saved(book)).text[drawing]), [...before, 'Picture 3']);
});

test('a changed picture takes the place of its group', async () => {
  const { book } = await resave(await grouped());
  const image = book.getWorksheet('Data').getImages()[1];
  const original = image.model;
  image.model = { ...original, imageId: 0 };
  assert.deepEqual(names((await saved(book)).text[drawing]), [
    'Picture 1',
    'Picture 2',
    'Connector 6',
    'Picture 3',
  ]);
  image.model = original;
  assert.ok(names((await saved(book)).text[drawing]).includes('Group 2'));
  image.range.tl.nativeCol = 3;
  assert.ok(!names((await saved(book)).text[drawing]).includes('Group 2'));
});

test('a group keeps a picture that is turned and described', async () => {
  const turned = picture(3, 'one')
    .replace('name="Photo 3"', '$& descr="A &quot;red&quot; dot"')
    .replace('<a:xfrm>', '<a:xfrm rot="2700000">');
  const { book, text } = await resave(
    await drawingFile({
      anchors: anchor(group(2, turned)),
      links: [['one', 'image', '../media/image1.png']],
    }),
  );
  const [{ range }] = book.getWorksheet('Data').getImages();
  assert.deepEqual([range.rotation, range.altText], [45, 'A "red" dot']);
  assert.deepEqual(names(text[drawing]), ['Group 2', 'Photo 3']);
  const copy = new Workbook();
  copy.model = book.model;
  assert.equal((await saved(copy)).text[drawing], text[drawing]);
  copy.getWorksheet('Data').getImages()[0].range.rotation = 0;
  assert.deepEqual(names((await saved(copy)).text[drawing]), ['Picture 1']);
});

test('two equal groups each stand for one picture', async () => {
  const item = anchor(group(2, picture(3, 'one')));
  const { book, text } = await resave(
    await drawingFile({ anchors: item + item, links: [['one', 'image', '../media/image1.png']] }),
  );
  assert.deepEqual(names(text[drawing]), ['Group 2', 'Photo 3', 'Group 2', 'Photo 3']);
  const [first] = book.getWorksheet('Data').getImages();
  first.range.tl.nativeRow = 0;
  const after = names((await saved(book)).text[drawing]);
  assert.deepEqual(after.toSorted(), ['Group 2', 'Photo 3', 'Picture 1']);
});

test('a group that cannot be kept leaves its picture', async () => {
  const { text } = await resave(
    await drawingFile({
      anchors: anchor(
        group(
          2,
          picture(3, 'one') +
            shape(
              4,
              'x',
              '<a:hlinkClick xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="none"/>',
            ),
        ),
      ),
      links: [['one', 'image', '../media/image1.png']],
    }),
  );
  assert.deepEqual(names(text[drawing]), ['Picture 1']);
});

test('a chart in a group and a chart in the shapes of a chart stay', async () => {
  const uri = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const ns = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
  const { text } = await resave(
    await drawingFile({
      anchors: anchor(group(2, chartFrame(3, 'c') + shape(4, 'x'))),
      links: [['c', 'chart', 'chart1']],
      parts: {
        chart1: chart('Outer', '<c:userShapes r:id="rId1"/>'),
        chartUserShapes1: `<c:userShapes xmlns:c="${ns}" xmlns:r="${uri}"><c:x r:id="rId8" r:embed="rId9"/></c:userShapes>`,
        chart2: chart('Inner'),
      },
      below: {
        chart1: [['rId1', 'chartUserShapes', 'chartUserShapes1']],
        chartUserShapes1: [
          ['rId8', 'chart', 'chart2'],
          ['rId9', 'image', '../media/image1.png'],
        ],
      },
    }),
  );
  assert.match(text['xl/charts/chart1.xml'], /Outer/);
  assert.match(text['xl/charts/chart2.xml'], /Inner/);
  const below = text['xl/drawings/_rels/chartShapes1.xml.rels'];
  assert.equal(target(below, 'rId8'), '../charts/chart2.xml');
  assert.equal(target(below, 'rId9'), '../media/image1.png');
});

test('kept drawings leave the output of other sheets alone', async () => {
  const { book } = await resave(await grouped());
  const other = book.getWorksheet('Other');
  other.addImage(0, 'A1:B2');
  const plain = new Workbook();
  plain.addWorksheet('Data');
  const sheet = plain.addWorksheet('Other');
  sheet.getCell('A1').value = 'other';
  sheet.addImage(plain.addImage({ extension: 'png', buffer: png() }), 'A1:B2');
  const name = 'xl/drawings/drawing2.xml';
  assert.equal((await saved(book)).text[name], (await saved(plain)).text[name]);
});
