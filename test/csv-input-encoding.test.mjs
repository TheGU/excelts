import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from '@thegu/excelts';
import { Readable } from 'node:stream';

function read(chunks, encoding, options = {}) {
  return new Workbook().csv.read(Readable.from(chunks), {
    parserOptions: { encoding },
    ...options,
  });
}
function split(bytes) {
  return Array.from(bytes, (value) => Uint8Array.of(value));
}

test('Node single-byte CSV encodings preserve Latin-1 or clear the ASCII high bit', async () => {
  const bytes = Uint8Array.of(0x80, 44, 0x85, 44, 0x9f, 44, 0xe9);
  for (const encoding of ['latin1', 'LATIN1', 'binary', 'Binary']) {
    const sheet = await read(split(bytes), encoding);
    assert.deepEqual(sheet.getRow(1).values.slice(1), ['\x80', '\x85', '\x9f', 'é']);
  }
  const ansi = await read([bytes], 'windows-1252');
  assert.deepEqual(ansi.getRow(1).values.slice(1), ['€', '…', 'Ÿ', 'é']);
  const masked = Buffer.from([0xc1, 0xe2, 0xac, 0xb3]);
  const sheet = await read([masked], 'AsCiI');
  assert.deepEqual(sheet.getRow(1).values.slice(1), ['Ab', 3]);
  assert.deepEqual([...masked], [0xc1, 0xe2, 0xac, 0xb3]);
});

test('UTF-16LE aliases handle split byte order marks, surrogate pairs and record separators', async () => {
  const text = '\ufeff\ufeff李,"😀\r\nsnow",42\r\nend,0,true';
  const bytes = Buffer.from(text, 'utf16le');
  for (const encoding of ['utf16le', 'UTF-16LE', 'ucs2', 'UcS-2']) {
    const sheet = await read(split(bytes), encoding, { maxInputBytes: bytes.length });
    assert.deepEqual(sheet.getRow(1).values.slice(1), ['\ufeff李', '😀\r\nsnow', 42]);
    assert.deepEqual(sheet.getRow(2).values.slice(1), ['end', 0, true]);
  }
});

test('byte encodings leave text chunks alone and decode large slices without changing their source', async () => {
  const full = Buffer.from(
    'prefix' + ('é'.repeat(30000) + ',').repeat(8) + 'end' + 'suffix',
    'latin1',
  );
  const view = full.subarray(6, -6);
  const sheet = await read(['☀,', view, ',雪'], 'binary');
  assert.equal(sheet.getCell('A1').value, '☀');
  assert.equal(sheet.getCell('I1').value, 'é'.repeat(30000));
  assert.equal(sheet.getCell('J1').value, 'end');
  assert.equal(sheet.getCell('K1').value, '雪');
  assert.equal(view[0], 0xe9);
});

test('invalid or interrupted input rolls back the worksheet and respects original byte counts', async () => {
  const book = new Workbook();
  const original = book.addWorksheet('Original');
  const valid = Buffer.from('good\r\n', 'utf16le');
  for (const [encoding, chunks, options] of [
    ['ucs2', [valid, Buffer.of(65)], {}],
    ['utf16le', [valid, Buffer.of(0, 0xd8)], {}],
    ['utf16le', [valid, Buffer.of(0, 0xd8), 'A'], {}],
    ['ucs-2', [valid], { maxInputBytes: valid.length - 1 }],
    ['binary', [Buffer.of(0xe9, 44, 0xe9)], { maxInputBytes: 2 }],
    ['missing-codec', [valid], {}],
  ]) {
    await assert.rejects(
      book.csv.read(Readable.from(chunks), { parserOptions: { encoding }, ...options }),
    );
    assert.deepEqual(book.worksheets, [original]);
  }
  const controller = new AbortController();
  await assert.rejects(
    book.csv.read(Readable.from([valid]), {
      signal: controller.signal,
      parserOptions: { encoding: 'ucs2' },
      map(value) {
        controller.abort();
        return value;
      },
    }),
    { name: 'AbortError' },
  );
  assert.deepEqual(book.worksheets, [original]);
});

test('CSV hex and Base64 labels format the original bytes before parsing records', async () => {
  for (const encoding of ['hex', 'base64', 'base64url']) {
    for (const length of [1, 2, 3, 4, 5, 6, 8191, 8192, 8193, 16383]) {
      const bytes = Buffer.alloc(length, 0xfb);
      const chunks = [bytes.subarray(0, 1), new Uint8Array(0), bytes.subarray(1)];
      const expected = bytes.toString(encoding);
      const sheet = await read(chunks, encoding, { map: (value) => value });
      assert.equal(sheet.getCell('A1').value, expected);
    }
    const mixed = await read([Buffer.of(255), ',', Buffer.of(254)], encoding, {
      map: (value) => value,
    });
    assert.deepEqual(mixed.getRow(1).values.slice(1), [
      Buffer.of(255).toString(encoding),
      Buffer.of(254).toString(encoding),
    ]);
    // The limit applies to the cell value, so avoid text that reads as a number.
    await assert.rejects(read([Buffer.alloc(50000, 0xfb)], encoding), /CSV cell text limit/);
  }
});
