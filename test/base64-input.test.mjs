import assert from 'node:assert/strict';
import test from 'node:test';
import { mkdtemp, writeFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { Workbook, ModelContainer, XlsxReadError } from '@thegu/excelts';

async function fixture() {
  const source = new Workbook();
  const sheet = source.addWorksheet('Report');
  sheet.getCell('A1').value = '梅';
  sheet.getCell('A2').value = { formula: '6*7', result: 42 };
  sheet.mergeCells('A1:B1');
  return source.xlsx.writeBuffer();
}
async function* chunks(input) {
  for (let start = 0; start < input.length; start += 17) yield input.subarray(start, start + 17);
}
for (const mode of ['standard', 'url', 'lines', 'unpadded']) {
  test(`document base64 input accepts ${mode} text, bytes, and split streams`, async () => {
    const bytes = await fixture();
    const standard = bytes.toString('base64');
    const text = {
      standard,
      url: bytes.toString('base64url'),
      lines: standard.replace(/.{76}/g, '$&\r\n'),
      unpadded: standard.replace(/=+$/, ''),
    }[mode];
    const encoded = Buffer.from(text);
    const options = { base64: true, limits: { maxInputBytes: encoded.length } };
    for (const copy of [
      await new Workbook().xlsx.load(text, options),
      await new Workbook().xlsx.load(encoded, options),
      await new Workbook().xlsx.load(Uint8Array.from(encoded).buffer, options),
      await new Workbook().xlsx.read(chunks(encoded), options),
    ]) {
      const sheet = copy.getWorksheet('Report');
      assert.equal(sheet.getCell('B1').value, '梅');
      assert.equal(sheet.getCell('A2').result, 42);
    }
  });
}
test('file and model-container adapters forward the base64 option and selective reading', async () => {
  const data = (await fixture()).toString('base64');
  const dir = await mkdtemp(join(tmpdir(), 'excelts-base64-'));
  try {
    const path = join(dir, 'report.txt');
    await writeFile(path, data);
    const options = { base64: true, ignoreNodes: ['mergeCells'] };
    const target = new Workbook();
    assert.equal(await target.xlsx.readFile(path, options), target);
    assert.equal(target.getWorksheet().getCell('B1').value, null);
    for (const load of [
      (c) => c.xlsx.load(data, options),
      (c) => c.xlsx.read(chunks(Buffer.from(data)), options),
      (c) => c.xlsx.readFile(path, options),
    ]) {
      const holder = new ModelContainer();
      assert.equal(await load(holder), holder);
      const restored = new Workbook();
      restored.model = holder.model;
      assert.equal(restored.getWorksheet().getCell('A1').value, '梅');
      assert.equal(restored.getWorksheet().getCell('B1').value, null);
    }
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});
test('base64 is explicit, reads settings once and snapshots visible bytes before returning', async () => {
  const bytes = await fixture();
  const text = bytes.toString('base64');
  const padded = Buffer.from('**' + text + '**');
  const view = padded.subarray(2, -2);
  let reads = 0;
  const options = {
    get base64() {
      reads++;
      return true;
    },
  };
  const target = new Workbook();
  const pending = target.xlsx.load(view, options);
  view.fill(0);
  await pending;
  assert.equal(reads, 1);
  assert.equal(target.getWorksheet().getCell('A2').result, 42);
  for (const options of [undefined, { base64: false }])
    await assert.rejects(target.xlsx.load(text, options), { code: 'ARCHIVE' });
  await assert.rejects(target.xlsx.load(bytes, { base64: 'true' }), TypeError);
  await assert.rejects(target.xlsx.load(bytes, { base64: null }), TypeError);
  let opened = false;
  await assert.rejects(
    target.xlsx.read(
      (async function* () {
        opened = true;
        yield bytes;
      })(),
      { base64: 1 },
    ),
    TypeError,
  );
  assert.equal(opened, false);
  await target.xlsx.load(bytes, { base64: false });
});
test('malformed base64, limits and cancellation leave the receiver intact', async () => {
  const book = new Workbook();
  const original = book.addWorksheet('Kept');
  const bytes = await fixture();
  const text = bytes.toString('base64');
  for (const input of [
    '',
    'A',
    'abc==',
    '=ABC',
    text + '!',
    'data:application/zip;base64,' + text,
    '☃' + text,
    Buffer.from([255, 254, 253]),
    'SGVsbG8=',
  ]) {
    await assert.rejects(
      book.xlsx.load(input, { base64: true }),
      (e) => e instanceof XlsxReadError && e.code === 'ARCHIVE',
    );
    assert.equal(book.getWorksheet(), original);
  }
  const options = { base64: true, limits: { maxInputBytes: text.length - 1 } };
  for (const input of [text, Buffer.from(text), '!'.repeat(text.length)]) {
    await assert.rejects(book.xlsx.load(input, options), (e) => e.limit === 'maxInputBytes');
  }
  await assert.rejects(
    book.xlsx.read(chunks(Buffer.from(text)), options),
    (e) => e.limit === 'maxInputBytes',
  );
  await assert.rejects(
    book.xlsx.load(text, { base64: true, limits: { maxCells: 1 } }),
    (e) => e.limit === 'maxCells',
  );
  await assert.rejects(
    book.xlsx.load(text, { base64: true, signal: AbortSignal.abort() }),
    (e) => e.code === 'ABORTED',
  );
  assert.equal(book.getWorksheet(), original);
});

test('URL-safe normalization stays bounded on long runs of either digit', async () => {
  const book = new Workbook();
  const input = '-_'.repeat(2 * 1024 * 1024);
  for (const payload of [input, Buffer.from(input)]) {
    await assert.rejects(
      book.xlsx.load(payload, { base64: true }),
      (e) => e instanceof XlsxReadError && e.code === 'ARCHIVE',
    );
  }
});
