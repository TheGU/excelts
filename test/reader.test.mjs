import test from 'node:test';
import assert from 'node:assert/strict';
import { Readable } from 'node:stream';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { Budget, XlsxReadError } from '../lib/xlsx/reader/budget.js';
import { openArchive } from '../lib/xlsx/reader/archive.js';
import { parseXml } from '../lib/xlsx/reader/xml.js';

const matches = (code) => (error) =>
  error instanceof XlsxReadError && error.code === code && !error.message.includes('privateMarker');
const tiny = zipSync({ 'a.xml': strToU8('abc'), 'b.xml': strToU8('def') }, { level: 0 });
test('ZIP exact budgets succeed and overages fail before publication', async () => {
  const limits = {
    maxInputBytes: tiny.length,
    maxEntries: 2,
    maxEntryBytes: 3,
    maxExpandedBytes: 6,
  };
  const parts = await openArchive(tiny, new Budget({ limits }));
  assert.deepEqual([...parts.keys()], ['a.xml', 'b.xml']);
  for (const [key, value] of Object.entries(limits)) {
    await assert.rejects(
      openArchive(tiny, new Budget({ limits: { [key]: value - 1 } })),
      matches('LIMIT'),
    );
  }
});
test('ZIP rejects incomplete archives, wrong CRC, unsafe names and cancellation', async () => {
  const bad = tiny.slice();
  bad[35] ^= 1;
  for (const bytes of [tiny.slice(0, -22), bad, zipSync({ '../privateMarker': strToU8('test') })]) {
    await assert.rejects(openArchive(bytes, new Budget()), matches('ARCHIVE'));
  }
  const stop = new AbortController();
  stop.abort();
  await assert.rejects(openArchive(tiny, new Budget({ signal: stop.signal })), matches('ABORTED'));
});

test('strict incremental XML enforces namespace, text, depth, element and attribute budgets', () => {
  const input = strToU8('<a xmlns="urn:test"><b c="123">é&amp;ü</b></a>');
  const root = parseXml(input, new Budget());
  assert.equal(root.uri, 'urn:test');
  assert.equal(root.children[0].text, 'é&ü');
  assert.equal(root.children[0].attrs.c, '123');
  for (const limits of [
    { maxDepth: 1 },
    { maxElements: 1 },
    { maxText: 2 },
    { maxAttributes: 1 },
  ]) {
    const bytes = limits.maxAttributes ? strToU8('<a b="1" c="2"/>') : input;
    assert.throws(() => parseXml(bytes, new Budget({ limits })), matches('LIMIT'));
  }
});
test('malformed XML errors never expose source strings or resolve entities', () => {
  for (const xml of [
    '<a>privateMarker</b>',
    '<a>&privateMarker;</a>',
    '<!DOCTYPE privateMarker><a/>',
    '<a/><b/>',
    '<a><b>',
    '<a x="1" x="2"/>',
  ]) {
    assert.throws(() => parseXml(strToU8(xml), new Budget()), matches('XML'));
  }
});

test('illegal XML characters, malformed UTF-8 and oversized opening tags fail closed', () => {
  for (const input of [
    strToU8('<a>\u0001</a>'),
    strToU8('<a x="\u0000"/>'),
    Uint8Array.of(60, 97, 62, 255, 60, 47, 97, 62),
  ]) {
    assert.throws(() => parseXml(input, new Budget()), matches('XML'));
  }
  assert.throws(
    () =>
      parseXml(
        strToU8('<a x="' + 'a'.repeat(10000) + '"/>'),
        new Budget({ limits: { maxTagLength: 5000 } }),
      ),
    matches('LIMIT'),
  );
});

test('an attribute of thousands of areas loads up to the limit for opening tags', async () => {
  const { Workbook, stream } = await import('@thegu/excelts');
  const seed = new Workbook();
  seed.addWorksheet('input').getCell('A1').value = 1;
  const parts = unzipSync(await seed.xlsx.writeBuffer());
  // 9,000 separate cells take 70 KB. The parser refuses 64 KiB on its own.
  const areas = Array.from({ length: 9000 }, (_, i) => `AB${2 * i + 1}`).join(' ');
  assert.ok(areas.length > 65_536);
  const part = 'xl/worksheets/sheet1.xml';
  parts[part] = strToU8(
    strFromU8(parts[part]).replace(
      '</sheetData>',
      `</sheetData><dataValidations><dataValidation type="whole" sqref="${areas}"><formula1>1</formula1></dataValidation></dataValidations>`,
    ),
  );
  const bytes = zipSync(parts);
  const load = (options) => new Workbook().xlsx.load(bytes, options);
  const read = async (options) => {
    const rows = [];
    for await (const sheet of new stream.xlsx.WorkbookReader(Readable.from([bytes]), options))
      for await (const row of sheet) rows.push(row.getCell(1).value);
    return rows;
  };
  const [sheet] = (await load()).worksheets;
  assert.equal(sheet.dataValidations.find('AB17999').type, 'whole');
  assert.deepEqual(await read(), [1]);
  const limited = { limits: { maxTagLength: 66_000 } };
  for (const run of [load, read])
    await assert.rejects(run(limited), { code: 'LIMIT', limit: 'maxTagLength' });
  // Text after a long tag still meets the ordinary checks.
  const long = `<a x="${'b'.repeat(70_000)}">`;
  assert.equal(parseXml(strToU8(long + 'text</a>'), new Budget()).text, 'text');
  assert.throws(() => parseXml(strToU8(long + '&unknown;</a>'), new Budget()), matches('XML'));
});

test('small deterministic mutations leave the prior model intact on rejection', async () => {
  const { Workbook } = await import('@thegu/excelts');
  const seed = new Workbook();
  seed.addWorksheet('input').addRow(['privateMarker', 3, false]);
  const bytes = await seed.xlsx.writeBuffer();
  let rejected = 0;
  for (let i = 1; i <= 32; i++) {
    const modified = Uint8Array.from(bytes);
    modified[Math.floor((i * bytes.length) / 33)] ^= 1 << (i % 8);
    const dest = new Workbook();
    const old = dest.addWorksheet('old');
    try {
      await dest.xlsx.load(modified);
    } catch (error) {
      assert.ok(error instanceof XlsxReadError);
      assert.ok(!error.message.includes('privateMarker'));
      assert.equal(dest.getWorksheet(), old);
      rejected++;
    }
  }
  assert.ok(rejected > 0);
});
