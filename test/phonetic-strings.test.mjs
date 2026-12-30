import assert from 'node:assert/strict';
import { Readable } from 'node:stream';
import test from 'node:test';
import { Workbook, stream } from '@thegu/excelts';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { phoneticBytes } from './phonetic-fixture.mjs';

const expected = ['東京', { richText: [{ text: '東', font: { bold: true } }, { text: '京' }] }];

test('multiple phonetic guides leave the original shared and inline labels intact', async () => {
  for (const shared of [false, true]) {
    const bytes = await phoneticBytes(shared);
    const book = await new Workbook().xlsx.load(bytes);
    assert.deepEqual(book.getWorksheet().getRow(1).values.slice(1), expected);
    const reader = new stream.xlsx.WorkbookReader(Readable.from([bytes]), {
      sharedStrings: 'emit',
    });
    const strings = [],
      rows = [];
    for await (const { eventType, value } of reader.parse()) {
      if (eventType === 'shared-strings') strings.push(value.text);
      if (eventType === 'worksheet') for await (const row of value) rows.push(row.values.slice(1));
    }
    assert.deepEqual(rows, [shared ? [{ sharedString: 0 }, { sharedString: 1 }] : expected]);
    assert.deepEqual(strings, shared ? expected : []);
    const saved = await book.xlsx.writeBuffer({ useSharedStrings: !shared });
    const xml = strFromU8(
      unzipSync(saved)[shared ? 'xl/worksheets/sheet1.xml' : 'xl/sharedStrings.xml'],
    );
    assert.doesNotMatch(xml, /rPh|phoneticPr|とう|きょう/);
    assert.deepEqual(
      (await new Workbook().xlsx.load(saved)).getWorksheet().getRow(1).values.slice(1),
      expected,
    );
  }
});

test('unusual phonetic markup is ignored and broken XML leaves the workbook intact', async () => {
  const book = new Workbook();
  const original = book.addWorksheet('Original');
  for (const shared of [true, false]) {
    const broken = await phoneticBytes(shared, '<rPh sb="0" eb="1"><t>invalid</t></rPh');
    await assert.rejects(book.xlsx.load(broken), { code: 'XML' });
    assert.equal(book.getWorksheet(), original);
    for (const suffix of [
      '<rPh sb="0" eb="1"><t>invalid</t><t>extra</t></rPh>',
      '<phoneticPr xmlns="urn:other" fontId="0"/>',
    ]) {
      const copy = await new Workbook().xlsx.load(await phoneticBytes(shared, suffix));
      assert.deepEqual(copy.getWorksheet().getRow(1).values.slice(1), expected);
    }
  }
});

test('plain text before rich runs stays at the start of shared and inline strings', async () => {
  const book = new Workbook();
  book.addWorksheet('Data').addRow(['shared']);
  const parts = unzipSync(await book.xlsx.writeBuffer({ useSharedStrings: true }));
  const runs = '<r><rPr><b/></rPr><t>z</t></r>';
  const edit = (path, from, to) => {
    const xml = strFromU8(parts[path]);
    assert.ok(xml.includes(from), path);
    parts[path] = strToU8(xml.replace(from, to));
  };
  edit(
    'xl/sharedStrings.xml',
    '<t xml:space="preserve">shared</t>',
    '<t xml:space="preserve">x y </t>' + runs,
  );
  edit(
    'xl/worksheets/sheet1.xml',
    '</row>',
    `<c r="B1" t="inlineStr"><is><t>xy</t>${runs}</is></c><c r="C1" t="inlineStr"><is><t/>${runs}</is></c></row>`,
  );
  const bytes = zipSync(parts);
  const bold = { font: { bold: true }, text: 'z' };
  const expected = [
    { richText: [{ text: 'x y ' }, bold] },
    { richText: [{ text: 'xy' }, bold] },
    { richText: [bold] },
  ];
  const loaded = await new Workbook().xlsx.load(bytes);
  assert.deepEqual(loaded.getWorksheet().getRow(1).values.slice(1), expected);
  const options = { sharedStrings: 'cache', styles: 'cache' };
  for await (const sheet of new stream.xlsx.WorkbookReader(Readable.from([bytes]), options))
    for await (const row of sheet) assert.deepEqual(row.values.slice(1), expected);
});
