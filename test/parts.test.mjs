import assert from 'node:assert/strict';
import { Readable } from 'node:stream';
import test from 'node:test';
import { Workbook, ModelContainer } from '@thegu/excelts';

const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const rels = 'http://schemas.openxmlformats.org/package/2006/relationships';
const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const stream = (xml) => Readable.from(Array.from(Buffer.from(xml), (b) => Buffer.from([b])));
const strings = '<sst xmlns="' + main + '" count="9"><si><t>李</t></si><si><t/></si></sst>';
const sheet = '<sheet name="Q1, 東京" sheetId="5" r:id="rId1"/>';
const workbook =
  '<workbook xmlns="' +
  main +
  '" xmlns:r="' +
  office +
  '"><sheets>' +
  sheet +
  '</sheets>' +
  '<definedNames><definedName name="Test" localSheetId="0">\'Q1, 東京\'!$B$2,\'Q1, 東京\'!$C$3</definedName></definedNames></workbook>';
const relationships =
  '<Relationships xmlns="' +
  rels +
  '"><Relationship Id="rId1" Type="' +
  office +
  '/hyperlink" Target="https://example.org/" TargetMode="External"/></Relationships>';

test('standalone XML readers preserve raw part metadata and leave workbook state alone', async () => {
  const book = new Workbook();
  const keep = book.addWorksheet('Keep');
  for (const { xlsx } of [book, new ModelContainer()]) {
    assert.deepEqual(await xlsx.parseSharedStrings(stream(strings)), {
      values: ['李', ''],
      count: 2,
    });
    assert.deepEqual(await xlsx.parseWorkbook(stream(workbook)), {
      sheets: [{ name: 'Q1, 東京', id: 5, state: undefined, rId: 'rId1' }],
      properties: {},
      views: undefined,
      calcProperties: {},
      definedNames: [
        { name: 'Test', localSheetId: 0, ranges: ["'Q1, 東京'!$B$2", "'Q1, 東京'!$C$3"] },
      ],
    });
    const [link] = await xlsx.parseRels(stream(relationships));
    assert.deepEqual(
      { ...link },
      {
        Id: 'rId1',
        Type: office + '/hyperlink',
        Target: 'https://example.org/',
        TargetMode: 'External',
      },
    );
  }
  assert.equal(book.getWorksheet(), keep);
});

test('standalone readers enforce XML, part and record limits', async () => {
  const { xlsx } = new Workbook();
  for (const [method, xml, limit] of [
    ['parseWorkbook', workbook, 'maxDefinedRanges'],
    ['parseWorkbook', workbook.replace(sheet, sheet + sheet), 'maxWorksheets'],
    ['parseSharedStrings', strings, 'maxSharedStrings'],
    [
      'parseRels',
      relationships.replace(
        '</Relationships>',
        '<Relationship Id="rId2" Type="t" Target="a"/></Relationships>',
      ),
      'maxRelationships',
    ],
    ['parseRels', relationships, 'maxInputBytes'],
    ['parseWorkbook', workbook, 'maxExpandedBytes'],
    ['parseSharedStrings', strings, 'maxEntryBytes'],
  ])
    await assert.rejects(xlsx[method](stream(xml), { limits: { [limit]: 1 } }), {
      code: 'LIMIT',
      limit,
    });
  await assert.rejects(xlsx.parseRels(stream(strings)), { code: 'PACKAGE' });
  await assert.rejects(xlsx.parseSharedStrings(stream('<sst/>')), { code: 'PACKAGE' });
  await assert.rejects(xlsx.parseSharedStrings(stream(strings.slice(0, -2))), { code: 'XML' });
  const { views, sheets } = await xlsx.parseWorkbook(
    stream(
      workbook.replace('<sheets>', '<bookViews><workbookView activeTab="-1"/></bookViews><sheets>'),
    ),
  );
  assert.equal(views?.[0]?.activeTab, undefined);
  assert.equal(sheets[0].id, 5);
  await assert.rejects(
    xlsx.parseWorkbook(stream(workbook.replace('sheetId="5"', 'sheetId="none"'))),
    { code: 'DATA' },
  );
});

test('cancellation of a pending part read closes the iterator', async () => {
  const controller = new AbortController();
  let closed = false;
  const waiting = {
    [Symbol.asyncIterator]() {
      return this;
    },
    next() {
      controller.abort();
      return new Promise(() => {});
    },
    async return() {
      closed = true;
      return { done: true };
    },
  };
  await assert.rejects(new Workbook().xlsx.parseRels(waiting, { signal: controller.signal }), {
    code: 'ABORTED',
  });
  assert.equal(closed, true);
});

test('standalone shared strings charge pronunciation text to the XML budget', async () => {
  const { xlsx } = new Workbook();
  const guide = '<rPh sb="0" eb="1"><t>リー</t></rPh>';
  const xml = strings.replace('</si>', guide + '</si>');
  // Namespace, count, base character, two offsets and two guide characters.
  const maxText = main.length + 6;
  assert.deepEqual(await xlsx.parseSharedStrings(stream(xml), { limits: { maxText } }), {
    values: ['李', ''],
    count: 2,
  });
  await assert.rejects(xlsx.parseSharedStrings(stream(xml), { limits: { maxText: maxText - 1 } }), {
    code: 'LIMIT',
    limit: 'maxText',
  });
});
