import test from 'node:test';
import assert from 'node:assert/strict';
import { PassThrough, Readable } from 'node:stream';
import { Workbook, stream } from '@thegu/excelts';
import { unzipSync, strFromU8, strToU8, zipSync } from 'fflate';

// A dynamic array formula is an array formula whose cell refers to the XLDAPR
// cell metadata. ExcelJS 4.4.0 drops both, so Excel shows it as {=...}.
const unzip = (bytes) =>
  Object.fromEntries(
    Object.entries(unzipSync(new Uint8Array(bytes))).map(([name, data]) => [name, strFromU8(data)]),
  );
const spill = () => ({
  formula: '_xlfn.UNIQUE(A1:A3)',
  shareType: 'array',
  ref: 'B1:B2',
  dynamic: true,
  result: 'x',
});
const create = () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  sheet.getCell('B1').value = spill();
  sheet.getCell('B2').value = 'y';
  sheet.getCell('C1').value = { formula: 'A1', shareType: 'array', ref: 'C1' };
  return book;
};
const load = async (bytes) => {
  const book = new Workbook();
  await book.xlsx.load(bytes);
  return book;
};
const cellXml = (parts, ref) =>
  parts['xl/worksheets/sheet1.xml'].match(new RegExp(`<c r="${ref}"[^>]*>`))[0];
const check = (bytes) => {
  const parts = unzip(bytes);
  assert.match(cellXml(parts, 'B1'), / cm="1"/);
  assert.doesNotMatch(cellXml(parts, 'C1'), / cm=/);
  assert.match(parts['xl/metadata.xml'], /name="XLDAPR"/);
  assert.match(parts['xl/metadata.xml'], /<xda:dynamicArrayProperties fDynamic="1"/);
  assert.match(
    parts['[Content_Types].xml'],
    /PartName="\/xl\/metadata\.xml" ContentType="[^"]+sheetMetadata\+xml"/,
  );
  assert.match(
    parts['xl/_rels/workbook.xml.rels'],
    /relationships\/sheetMetadata" Target="metadata\.xml"/,
  );
};

test('a dynamic array formula stays dynamic through loads and model copies', async () => {
  const bytes = await create().xlsx.writeBuffer();
  check(bytes);
  const loaded = await load(bytes);
  const sheet = loaded.getWorksheet('Data');
  assert.deepEqual(sheet.getCell('B1').value, spill());
  assert.equal(sheet.getCell('C1').value.dynamic, undefined);
  check(await loaded.xlsx.writeBuffer());
  const copy = new Workbook();
  copy.model = loaded.model;
  check(await copy.xlsx.writeBuffer());
  // An edit of the grid moves the formula as an array formula.
  sheet.spliceRows(1, 0, []);
  assert.equal(sheet.getCell('B2').value.dynamic, true);
  assert.equal(sheet.getCell('B2').value.ref, 'B2:B3');
});

test('a workbook without dynamic formulas has no metadata part', async () => {
  const book = create();
  book.getWorksheet('Data').getCell('B1').value = { ...spill(), dynamic: false };
  const parts = unzip(await book.xlsx.writeBuffer());
  assert.equal(parts['xl/metadata.xml'], undefined);
  assert.doesNotMatch(parts['[Content_Types].xml'], /sheetMetadata/);
});

test('only an array formula can be dynamic', () => {
  const cell = new Workbook().addWorksheet().getCell('A1');
  assert.throws(() => (cell.value = { formula: 'A2', dynamic: true }), /array formula/);
  assert.throws(
    () => (cell.value = { formula: 'A2', shareType: 'array', ref: 'A1', dynamic: 1 }),
    TypeError,
  );
});

test('both streaming paths keep dynamic array formulas', async () => {
  const output = new PassThrough();
  const chunks = [];
  output.on('data', (chunk) => chunks.push(chunk));
  const writer = new stream.xlsx.WorkbookWriter({ stream: output });
  const sheet = writer.addWorksheet('Data');
  sheet.getCell('B1').value = spill();
  sheet.getCell('C1').value = { formula: 'A1', shareType: 'array', ref: 'C1' };
  sheet.getRow(1).commit();
  await writer.commit();
  const bytes = Buffer.concat(chunks);
  check(bytes);
  const reader = new stream.xlsx.WorkbookReader(Readable.from([bytes]), {
    worksheets: 'emit',
    styles: 'cache',
    sharedStrings: 'cache',
  });
  const found = [];
  for await (const worksheet of reader)
    for await (const row of worksheet) found.push(row.getCell(2).value, row.getCell(3).value);
  assert.equal(found[0].dynamic, true);
  assert.equal(found[1].dynamic, undefined);
});

// Excel also writes other kinds of metadata, and files can carry anything.
for (const [title, edit] of [
  ['a broken part', () => '<metadata'],
  ['another root', () => '<other/>'],
  ['another metadata kind', (xml) => xml.replaceAll('XLDAPR', 'XLMDX')],
  ['a collapsed flag only', (xml) => xml.replace('fDynamic="1"', 'fDynamic="0"')],
  ['an index past the records', (xml) => xml.replace('v="0"', 'v="7"')],
  ['no part', () => undefined],
]) {
  test(`metadata with ${title} leaves a fixed array formula`, async () => {
    const files = unzipSync(new Uint8Array(await create().xlsx.writeBuffer()));
    const changed = edit(strFromU8(files['xl/metadata.xml']));
    if (changed === undefined) delete files['xl/metadata.xml'];
    else files['xl/metadata.xml'] = strToU8(changed);
    const loaded = await load(zipSync(files));
    const value = loaded.getWorksheet('Data').getCell('B1').value;
    assert.equal(value.shareType, 'array');
    assert.equal(value.dynamic, undefined);
  });
}

test('metadata parsing stays within the read limits', async () => {
  const files = unzipSync(new Uint8Array(await create().xlsx.writeBuffer()));
  const xml = strFromU8(files['xl/metadata.xml']);
  files['xl/metadata.xml'] = strToU8(
    xml.replace('</metadata>', '<a/>'.repeat(5000) + '</metadata>'),
  );
  await assert.rejects(
    new Workbook().xlsx.load(zipSync(files), { limits: { maxElements: 2000 } }),
    {
      code: 'LIMIT',
    },
  );
});
