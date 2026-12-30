import assert from 'node:assert/strict';
import { test } from 'node:test';
import { Workbook } from '@thegu/excelts';
import { strFromU8, strToU8, zipSync } from 'fflate';
import {
  anchor,
  chart,
  chartFrame,
  chartNs,
  compatibility,
  corners,
  declarations,
  drawingFile,
  drawingNs,
  frame,
  main,
  office,
  picture,
  png,
  rels,
  resave,
  saved,
  shape,
} from './kept-fixture.mjs';

const drawing = 'xl/drawings/drawing1.xml';
const drawingRels = 'xl/drawings/_rels/drawing1.xml.rels';
const anchorsIn = (text) => text.match(/<xdr:(two|one)CellAnchor.*?<\/xdr:\1CellAnchor>/g) ?? [];
const parts = (files, folder) => Object.keys(files).filter((name) => name.startsWith(folder));

test('a chart stays in the file with everything below it', async () => {
  const shapes = `<c:userShapes xmlns:c="${chartNs}" xmlns:a="${main}"><cdr:relSizeAnchor xmlns:cdr="http://schemas.openxmlformats.org/drawingml/2006/chartDrawing"><cdr:from><cdr:x>0.1</cdr:x><cdr:y>0.2</cdr:y></cdr:from></cdr:relSizeAnchor></c:userShapes>`;
  const style = (name) =>
    `<cs:${name} xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" id="201"/>`;
  const source = {
    chart1: chart(
      'Sales &amp; more',
      `<c:externalData r:id="rId4"><c:autoUpdate val="0"/></c:externalData><c:userShapes r:id="rId3"/>`,
    ),
    chartStyle1: style('chartStyle'),
    chartColorStyle1: style('colorStyle'),
    chartUserShapes1: shapes,
    'embeddings/book.xlsx': Uint8Array.of(80, 75, 3, 4, 0, 255),
  };
  const bytes = await drawingFile({
    anchors: anchor(chartFrame(7, 'rId9')),
    links: [['rId9', 'chart', 'chart1']],
    parts: source,
    below: {
      chart1: [
        ['rId1', 'chartStyle', 'chartStyle1'],
        ['rId2', 'chartColorStyle', 'chartColorStyle1'],
        ['rId3', 'chartUserShapes', 'chartUserShapes1'],
        ['rId4', 'package', 'embeddings/book.xlsx'],
      ],
    },
  });
  const { text, files } = await resave(bytes);
  assert.ok(text['xl/charts/chart1.xml'].endsWith(source.chart1));
  assert.ok(text['xl/charts/style1.xml'].endsWith(source.chartStyle1));
  assert.ok(text['xl/charts/colors1.xml'].endsWith(source.chartColorStyle1));
  assert.ok(text['xl/drawings/chartShapes1.xml'].endsWith(shapes));
  assert.deepEqual(files['xl/embeddings/workbook1.xlsx'], source['embeddings/book.xlsx']);
  assert.match(text[drawing], /<c:chart [^>]*r:id="rId1"\/>/);
  assert.equal(
    text[drawingRels].match(/<Relationship .*\/>/)[0],
    `<Relationship Id="rId1" Type="${office}/chart" Target="../charts/chart1.xml"/>`,
  );
  assert.equal(anchorsIn(text[drawing]).length, 1);
  assert.match(text['xl/worksheets/sheet1.xml'], /<drawing r:id="rId1"\/>/);
  const types = text['[Content_Types].xml'];
  for (const [path, type] of [
    ['charts/chart1.xml', 'vnd.openxmlformats-officedocument.drawingml.chart+xml'],
    ['charts/style1.xml', 'vnd.ms-office.chartstyle+xml'],
    ['charts/colors1.xml', 'vnd.ms-office.chartcolorstyle+xml'],
    ['drawings/chartShapes1.xml', 'vnd.openxmlformats-officedocument.drawingml.chartshapes+xml'],
    ['embeddings/workbook1.xlsx', 'vnd.openxmlformats-officedocument.spreadsheetml.sheet'],
  ])
    assert.ok(types.includes(`PartName="/xl/${path}" ContentType="application/${type}"`), path);
  // A second pass changes nothing.
  assert.deepEqual((await resave(zipSync(files))).text, text);
});

test('shapes, pictures and links keep their order and get relationships of their own', async () => {
  const link = (id, attributes = '') =>
    `<a:hlinkClick xmlns:r="${office}" r:id="${id}"${attributes}/>`;
  const fill = `<a:blipFill><a:blip xmlns:r="${office}" r:embed="photo"/></a:blipFill>`;
  const bytes = await drawingFile({
    anchors:
      anchor(shape(1, 'below', link('web'))) +
      anchor(picture(2, 'photo'), 2) +
      anchor(
        shape(3, 'between', link('place')).replace('<a:solidFill>', fill + '<a:solidFill>'),
        3,
      ) +
      anchor(picture(4, 'photo'), 4) +
      anchor(shape(2, 'above', link('', ' action="ppaction://noaction"')), 5),
    links: [
      ['web', 'hyperlink', 'https://example.org/?a=1&amp;b=2', 'External'],
      ['place', 'hyperlink', '#Other!A1'],
      ['photo', 'image', '../media/image1.png'],
    ],
  });
  const { book, text, files } = await resave(bytes);
  const sheet = book.getWorksheet('Data');
  assert.equal(sheet.getImages().length, 2);
  const order = anchorsIn(text[drawing]).map((item) => /<a:t>(\w+)|name="(Picture \d)"/.exec(item));
  assert.deepEqual(
    order.map(([, word, name]) => word ?? name),
    ['below', 'Picture 1', 'between', 'Picture 2', 'above'],
  );
  // Pictures give way to the IDs of shapes.
  assert.deepEqual(
    [...text[drawing].matchAll(/<xdr:cNvPr id="(\d+)" name="(\w)/g)].map(
      ([, id, kind]) => kind + id,
    ),
    ['S1', 'P4', 'S3', 'P5', 'S2'],
  );
  assert.equal(parts(files, 'xl/media/').length, 1);
  const links = Object.fromEntries(
    [...text[drawingRels].matchAll(/Id="(\w+)" Type="[^"]*\/(\w+)" Target="([^"]*)"([^/]*)/g)].map(
      ([, id, ...rest]) => [id, rest],
    ),
  );
  assert.deepEqual(Object.values(links), [
    ['image', '../media/image1.png', ''],
    ['hyperlink', 'https://example.org/?a=1&amp;b=2', ' TargetMode="External"'],
    ['hyperlink', '#Other!A1', ''],
    ['image', '../media/image1.png', ''],
  ]);
  assert.match(text[drawing], /r:id="" action="ppaction:\/\/noaction"/);
  // A new picture lies above everything else.
  sheet.addImage(0, 'A1:B2');
  assert.match(anchorsIn((await saved(book)).text[drawing]).at(-1), /Picture 3/);
});

test('an anchor keeps the declarations of its drawing', async () => {
  const extra = 'xmlns:mc="' + compatibility + '" xmlns:x="urn:x" mc:Ignorable="x"';
  const object = shape(1, 'text').replace('macro=""', 'macro="" x:note="1"');
  const plain = (text) =>
    text.replaceAll('xdr:', '').replace('<a:t>', '<a:t xml:space="preserve"> ');
  const { text } = await resave(
    await drawingFile({
      tag: 'wsDr',
      root: `xmlns="${drawingNs}" xmlns:a="${main}" ${extra}`,
      anchors: plain(anchor(object)),
    }),
  );
  assert.ok(
    text[drawing].endsWith(
      `<twoCellAnchor xmlns="${drawingNs}" ${extra}>` +
        plain(anchor(object)).slice('<twoCellAnchor>'.length) +
        '</xdr:wsDr>',
    ),
  );
  // This prefix means something else inside the anchor than in the written root.
  const swapped = await resave(
    await drawingFile({
      tag: 'a:wsDr',
      root: `xmlns:a="${drawingNs}" xmlns:xdr="${main}"`,
      anchors: anchor(shape(1, 'text'))
        .replaceAll('xdr:', 'b:')
        .replaceAll('a:', 'xdr:')
        .replaceAll('b:', 'a:'),
    }),
  );
  assert.match(
    swapped.text[drawing],
    new RegExp(
      `r="[^"]*"><a:twoCellAnchor xmlns:a="${drawingNs}" xmlns:xdr="${main}"><a:from><a:col>1<`,
    ),
  );
});

test('a sheet with nothing but shapes needs no relationships, and one without any no drawing', async () => {
  const absolute = `<xdr:absoluteAnchor><xdr:pos x="1" y="2"/><xdr:ext cx="3" cy="4"/>${shape(1, 'fixed')}<xdr:clientData/></xdr:absoluteAnchor>`;
  const { book, text } = await resave(await drawingFile({ anchors: absolute }));
  assert.ok(text[drawing].endsWith(absolute + '</xdr:wsDr>'));
  assert.equal(text[drawingRels], undefined);
  assert.equal(book.getWorksheet('Data').getImages().length, 0);
  const none = await resave(await drawingFile({ anchors: absolute }), { ignoreNodes: ['drawing'] });
  assert.equal(none.text[drawing], undefined);
  assert.doesNotMatch(none.text['xl/worksheets/sheet1.xml'], /<drawing/);
  const empty = await resave(await drawingFile({ anchors: '' }));
  assert.equal(empty.text[drawing], undefined);
});

/** The words in the shapes and the titles of the charts that a file still has after a save. */
async function survivors(options, load) {
  const { text } = await resave(await drawingFile(options), load);
  return Object.entries(text)
    .filter(([name]) => /^xl\/(drawings|charts)\/\w+\.xml$/.test(name))
    .flatMap(([, content]) => [...content.matchAll(/<a:t>(\w+)</g)].map(([, word]) => word))
    .sort();
}
const next = anchor(shape(9, 'next'), 9);

test('an object that needs something else is left out alone', async () => {
  const control = `<a:extLst><a:ext uri="{63B3BB69-23CF-44E3-9099-C40C66FF867C}"><a14:compatExt xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" spid="_x0000_s1025"/></a:ext></a:extLst>`;
  const refers = (id) => `<a:hlinkClick xmlns:r="${office}" r:id="${id}"/>`;
  const objects = {
    control: shape(1, 'control', control),
    slicer: frame(1, '', 'http://schemas.microsoft.com/office/drawing/2010/slicer'),
    'no relationship': shape(1, 'gone', refers('rId1')),
    'missing part': chartFrame(1, 'missing'),
    'empty reference': chartFrame(1, ''),
    'no reference': chartFrame(1, 'x').replace(' r:id="x"', ''),
    'other kind': shape(1, 'gone', refers('ole')),
    'linked picture': shape(1, 'gone', refers('linked')),
    'old part': shape(1, 'gone', refers('part')),
    outside: chartFrame(1, 'outside'),
  };
  const links = [
    ['missing', 'chart', 'charts/none.xml'],
    ['ole', 'oleObject', '../media/image1.png'],
    ['linked', 'image', 'https://example.org/a.png', 'External'],
    ['part', 'hyperlink', '../worksheets/sheet1.xml'],
    ['outside', 'chart', '../../../secret.xml'],
  ];
  for (const [name, object] of Object.entries(objects)) {
    const options = { anchors: anchor(object) + next, links };
    assert.deepEqual(await survivors(options), ['next'], name);
    const { text } = await resave(await drawingFile(options));
    assert.equal(anchorsIn(text[drawing]).length, 1, name);
  }
  const incomplete = [
    `<xdr:twoCellAnchor>${shape(1, 'gone')}<xdr:clientData/></xdr:twoCellAnchor>`,
    anchor(''),
    anchor(shape(1, 'gone')).replace('<xdr:from>', '<xdr:from note="1">'),
    // A number that JavaScript cannot hold would be written in another form.
    anchor(shape(1, 'gone')).replace(/<xdr:colOff>\d+/, `<xdr:colOff>1${'0'.repeat(22)}`),
    `<xdr:sp>${shape(1, 'gone')}</xdr:sp>`,
    `<mc:AlternateContent xmlns:mc="${compatibility}"/>`,
  ];
  for (const anchors of incomplete)
    assert.deepEqual(await survivors({ anchors: anchors + next }), ['next'], anchors);
});

test('a broken chart part is left out with its anchor and nothing else', async () => {
  const load = (parts, below = {}, links = [['rId1', 'chart', 'chart1']]) =>
    survivors({ anchors: anchor(chartFrame(1, 'rId1')) + next, links, parts, below });
  assert.deepEqual(await load({ chart1: chart('Sales') }), ['Sales', 'next']);
  const refers = chart('Sales', '<c:userShapes r:id="rId1"/>');
  const shapes = (extra) =>
    `<c:userShapes xmlns:c="${chartNs}" xmlns:r="${office}">${extra}</c:userShapes>`;
  const cases = {
    'document type': [{ chart1: '<!DOCTYPE c:chartSpace>' + chart('Sales') }],
    entity: [{ chart1: chart('&sales;') }],
    truncated: [{ chart1: chart('Sales').slice(0, -20) }],
    encoding: [{ chart1: Uint8Array.of(0x3c, 0xff) }],
    empty: [{ chart1: '' }],
    root: [{ chart1: `<xdr:wsDr ${declarations}/>` }],
    prefix: [{ chart1: chart('Sales', '<constructor:x/>') }],
    'no relationships': [{ chart1: refers }],
    'missing part': [{ chart1: refers }, { chart1: [['rId1', 'chartUserShapes', 'none.xml']] }],
    'other kind': [
      { chart1: refers, chart2: chart('Other') },
      { chart1: [['rId1', 'chart', 'chart2']] },
    ],
    'repeated ID': [
      { chart1: refers, chartUserShapes1: shapes('') },
      {
        chart1: [
          ['rId1', 'chartUserShapes', 'chartUserShapes1'],
          ['rId1', 'image', '../media/image1.png'],
        ],
      },
    ],
    cycle: [
      { chart1: refers, chartUserShapes1: shapes('<c:x r:id="rId1"/>') },
      {
        chart1: [['rId1', 'chartUserShapes', 'chartUserShapes1']],
        chartUserShapes1: [['rId1', 'chart', 'chart1']],
      },
    ],
    strict: [
      { chart1: chart('Sales').replaceAll(chartNs, 'http://purl.oclc.org/ooxml/drawingml/chart') },
    ],
  };
  for (const [name, [source, below]] of Object.entries(cases))
    assert.deepEqual(await load(source, below), ['next'], name);
  // Malformed relationships are no reason to refuse the file either.
  const broken = await drawingFile({
    anchors: anchor(chartFrame(1, 'rId1')) + next,
    links: [['rId1', 'chart', 'chart1']],
    parts: { chart1: chart('Sales'), 'charts/_rels/chart1.xml.rels': '<Relationships' },
  });
  assert.equal(parts((await resave(broken)).files, 'xl/charts/').length, 0);
});

test('a chart does without its broken style, and two charts share a part', async () => {
  const bytes = await drawingFile({
    anchors:
      anchor(chartFrame(1, 'rId1')) +
      anchor(chartFrame(2, 'rId2'), 6) +
      anchor(chartFrame(3, 'rId1'), 9),
    links: [
      ['rId1', 'chart', 'chart1'],
      ['rId2', 'chart', 'chart2'],
    ],
    parts: {
      chart1: chart('First', '<c:userShapes r:id="s"/>'),
      chart2: chart('Second', '<c:userShapes r:id="s"/>'),
      chartStyle1: '<broken',
      chartUserShapes1: `<c:userShapes xmlns:c="${chartNs}"/>`,
    },
    below: {
      chart1: [
        ['s', 'chartUserShapes', 'chartUserShapes1'],
        ['rId7', 'chartStyle', 'chartStyle1'],
      ],
      chart2: [['s', 'chartUserShapes', 'chartUserShapes1']],
    },
  });
  const { files, text } = await resave(bytes);
  assert.deepEqual(parts(files, 'xl/charts/'), [
    'xl/charts/chart1.xml',
    'xl/charts/_rels/chart1.xml.rels',
    'xl/charts/chart2.xml',
    'xl/charts/_rels/chart2.xml.rels',
  ]);
  assert.doesNotMatch(text['xl/charts/_rels/chart1.xml.rels'], /chartStyle/);
  assert.deepEqual(
    [...text[drawing].matchAll(/<c:chart [^>]*r:id="(\w+)"/g)].map(([, id]) => id),
    ['rId1', 'rId2', 'rId1'],
  );
});

test('a chart that reads another workbook is left out', async () => {
  const load = (reference) =>
    survivors({
      anchors: anchor(chartFrame(1, 'rId1')) + next,
      links: [['rId1', 'chart', 'chart1']],
      parts: { chart1: chart('Sales').replace('Data!$A$1:$A$3', reference) },
    });
  for (const reference of ['[1]Data!$A$1:$A$3', "'[12]My data'!$A$1", '(Data!$A$1,[2]Data!$A$2)'])
    assert.deepEqual(await load(reference), ['next'], reference);
  // Zero is the workbook itself.
  assert.deepEqual(await load('[0]!Amounts'), ['Sales', 'next']);
});

test('printer settings of a chart are left out without the chart', async () => {
  const settings = `<c:printSettings><c:pageSetup orientation="landscape" r:id="rId1"/><c:legacyDrawingHF r:id="rId2"/></c:printSettings>`;
  const { text } = await resave(
    await drawingFile({
      anchors: anchor(chartFrame(1, 'rId1')),
      links: [['rId1', 'chart', 'chart1']],
      parts: { chart1: chart('Sales', settings), 'printerSettings/p.bin': png() },
      below: { chart1: [['rId1', 'printerSettings', 'printerSettings/p.bin']] },
    }),
  );
  assert.match(
    text['xl/charts/chart1.xml'],
    /<c:pageSetup orientation="landscape"\/><\/c:printSettings>/,
  );
});

test('a picture outside the media folder stays with the shape that shows it', async () => {
  const { book, files, text } = await resave(
    await drawingFile({
      anchors: anchor(
        shape(1, 'text').replace(
          '<a:solidFill>',
          `<a:blipFill><a:blip xmlns:r="${office}" r:embed="a"/></a:blipFill><a:solidFill>`,
        ),
      ),
      links: [['a', 'image', '../shapes/photo.png']],
      parts: { 'shapes/photo.png': png() },
    }),
  );
  assert.equal(book.media.length, 1);
  assert.deepEqual(files['xl/media/picture1.png'], png());
  assert.match(text[drawingRels], /Target="\.\.\/media\/picture1\.png"/);
});

test('limits on kept content stop the read', async () => {
  const bytes = await drawingFile({
    anchors: anchor(chartFrame(1, 'rId1')) + anchor(chartFrame(2, 'rId2')),
    links: [
      ['rId1', 'chart', 'chart1'],
      ['rId2', 'chart', 'chart2'],
    ],
    parts: { chart1: chart('First'), chart2: chart('Second' + ' x'.repeat(5000)) },
  });
  const load = (limits) => new Workbook().xlsx.load(bytes, { limits });
  await load({ maxKeptParts: 2, maxKeptBytes: 20_000 });
  await assert.rejects(load({ maxKeptParts: 1 }), { code: 'LIMIT', limit: 'maxKeptParts' });
  await assert.rejects(load({ maxKeptBytes: 10_000 }), { code: 'LIMIT', limit: 'maxKeptBytes' });
  await assert.rejects(new Workbook().xlsx.load(bytes, { signal: AbortSignal.abort() }), {
    code: 'ABORTED',
  });
  // The declarations of the root count each time that an anchor repeats them.
  const wide = await drawingFile({
    root: `${declarations} xmlns:x="urn:${'x'.repeat(10_000)}"`,
    anchors: next.repeat(20),
  });
  await assert.rejects(new Workbook().xlsx.load(wide, { limits: { maxKeptBytes: 100_000 } }), {
    limit: 'maxKeptBytes',
  });
  // A long chain of parts ends as well.
  const chain = { parts: {}, below: {} };
  for (let i = 1; i < 80; i += 2) {
    chain.parts['chart' + i] = chart('Sales', '<c:userShapes r:id="a"/>');
    chain.parts['chartUserShapes' + (i + 1)] =
      `<c:userShapes xmlns:c="${chartNs}" xmlns:r="${office}"><c:x r:id="a"/></c:userShapes>`;
    chain.below['chart' + i] = [['a', 'chartUserShapes', 'chartUserShapes' + (i + 1)]];
    chain.below['chartUserShapes' + (i + 1)] = [['a', 'chart', 'chart' + (i + 2)]];
  }
  const long = await drawingFile({
    anchors: anchor(chartFrame(1, 'rId1')),
    links: [['rId1', 'chart', 'chart1']],
    ...chain,
  });
  await assert.rejects(new Workbook().xlsx.load(long), { limit: 'maxDepth' });
});

test('a chart of Excel 2007 keeps the version that its defaults depend on', async () => {
  const load = async (edit) => {
    const file = {
      anchors: anchor(chartFrame(1, 'rId1')),
      links: [['rId1', 'chart', 'chart1']],
      parts: { chart1: chart('Sales') },
      edit,
    };
    const { book, text } = await resave(await drawingFile(file));
    return { book, app: text['docProps/app.xml'], workbook: text['xl/workbook.xml'] };
  };
  const change = (name, from, to) => (files) => {
    files[name] = strToU8(strFromU8(files[name]).replace(from, to));
  };
  const other = await load();
  assert.doesNotMatch(other.app + other.workbook, /AppVersion|fileVersion/);
  for (const [name, edit] of [
    ['properties', change('docProps/app.xml', '</Prop', '<AppVersion>12.0000</AppVersion></Prop')],
    ['workbook', change('xl/workbook.xml', '<sheets>', '<fileVersion lastEdited="4"/><sheets>')],
  ]) {
    const { app, workbook, book } = await load(edit);
    assert.match(app, /<AppVersion>12\.0000<\/AppVersion>/, name);
    assert.match(workbook, /<workbook [^>]*><fileVersion [^>]*lastEdited="4"/, name);
    const copy = new Workbook();
    copy.model = structuredClone(book.model);
    assert.match((await saved(copy)).text['docProps/app.xml'], /<AppVersion>12/);
    book.removeWorksheet(1);
    assert.doesNotMatch((await saved(book)).text['docProps/app.xml'], /AppVersion/);
  }
  const later = change('docProps/app.xml', '</Prop', '<AppVersion>16.0300</AppVersion></Prop');
  assert.doesNotMatch((await load(later)).app, /AppVersion/);
});
