import assert from 'node:assert/strict';
import test from 'node:test';
import { mkdtemp, readFile, rm, writeFile, access } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { Readable, Writable } from 'node:stream';
import { strToU8 } from 'fflate';
import { Workbook, XlsxReadError, stream } from '@thegu/excelts';
import { readCompound, writeCompound } from '../lib/xlsx/crypto/compound.js';
import { decryptPackage, encryptPackage } from '../lib/xlsx/crypto/office.js';
import { Budget } from '../lib/xlsx/reader/budget.js';
import {
  agileSha1,
  agileSha512,
  agileSha256,
  agileDefault,
  standard,
} from './encrypted-fixtures.mjs';

const fixtures = [
  [agileSha1, 'Pass wörd'],
  [agileSha512, 'secret'],
  [agileSha256, 'secret'],
  [standard, 'secret'],
];
const load = (bytes, options) => new Workbook().xlsx.load(bytes, options);
const failure = (code, message) => (error) => {
  assert.ok(error instanceof XlsxReadError, String(error));
  assert.equal(error.code, code, error.message);
  if (message) assert.match(error.message, message);
  return true;
};
function checkContent(book) {
  const sheet = book.getWorksheet('Data');
  assert.equal(sheet.getCell('A1').value, 'synthetic');
  assert.equal(sheet.getCell('B1').value, 42);
}
function source() {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  sheet.getCell('A1').value = 'synthetic';
  sheet.getCell('B1').value = 42;
  return book;
}
// The two streams of a container, so that a test can change them.
function streams(file) {
  const container = readCompound(file, new Budget());
  return {
    info: container.read('EncryptionInfo'),
    data: container.read('EncryptedPackage'),
  };
}
const container = ({ info, data }) =>
  writeCompound([
    { name: 'EncryptionInfo', data: info },
    { name: 'EncryptedPackage', data },
  ]);
function editXml(file, from, to) {
  const { info, data } = streams(file);
  const xml = Buffer.from(info.subarray(8)).toString();
  assert.match(xml, from);
  return container({
    info: Buffer.concat([info.subarray(0, 8), Buffer.from(xml.replace(from, to))]),
    data,
  });
}

test('loads Agile and Standard files that other tools encrypted', async () => {
  for (const [fixture, password] of fixtures) checkContent(await load(fixture(), { password }));
});

test('read and readFile take the password too', async () => {
  const options = { password: 'secret' };
  checkContent(await new Workbook().xlsx.read(Readable.from([agileSha512()]), options));
  const folder = await mkdtemp(join(tmpdir(), 'excelts-'));
  try {
    const path = join(folder, 'locked.xlsx');
    await writeFile(path, standard());
    checkContent(await new Workbook().xlsx.readFile(path, options));
    const base64 = Buffer.from(agileSha512()).toString('base64');
    checkContent(await load(base64, { ...options, base64: true }));
  } finally {
    await rm(folder, { recursive: true, force: true });
  }
});

test("Excel's fixed password opens without one", async () => {
  checkContent(await load(agileDefault()));
  checkContent(await load(agileDefault(), { password: '' }));
  await assert.rejects(load(agileDefault(), { password: 'x' }), failure('PASSWORD'));
});

test('a missing or wrong password has its own code and leaves the workbook', async () => {
  const book = source();
  for (const [fixture] of fixtures) {
    for (const password of fixture === standard ? [undefined] : [undefined, null, ''])
      await assert.rejects(
        book.xlsx.load(fixture(), { password }),
        failure('ENCRYPTED', /needs a password/),
      );
    await assert.rejects(
      book.xlsx.load(fixture(), { password: 'Secret' }),
      failure('PASSWORD', /^Wrong password$/),
    );
  }
  checkContent(book);
});

test('another password type fails before any work, and a plain file ignores one', async () => {
  const input = {
    [Symbol.asyncIterator]() {
      throw new Error('read');
    },
  };
  for (const password of [1, true, {}, ['secret']]) {
    await assert.rejects(new Workbook().xlsx.read(input, { password }), TypeError);
    await assert.rejects(load(agileSha512(), { password }), TypeError);
  }
  const plain = await source().xlsx.writeBuffer();
  checkContent(await load(plain, { password: 'anything' }));
});

test('the streaming reader asks for the document reader', async () => {
  const reader = new stream.xlsx.WorkbookReader(Readable.from([agileSha512()]));
  await assert.rejects(
    async () => {
      for await (const sheet of reader) assert.fail(sheet.name);
    },
    failure('ENCRYPTED', /^Use the document reader$/),
  );
});

test('a password writes an Agile file as Excel does', async () => {
  const book = source();
  const file = await book.xlsx.writeBuffer({ password: 'Sécret 🔑' });
  assert.equal(file.subarray(0, 8).toString('hex'), 'd0cf11e0a1b11ae1');
  for (const text of ['synthetic', 'PK\u0003\u0004', 'sheet1.xml', 'Sécret'])
    assert.equal(file.indexOf(text), -1);
  const { info } = streams(file);
  assert.equal(Buffer.from(info.subarray(0, 8)).toString('hex'), '0400040040000000');
  const xml = Buffer.from(info.subarray(8)).toString();
  for (const part of [
    'spinCount="100000"',
    'keyBits="256"',
    'hashAlgorithm="SHA512"',
    'saltSize="16"',
    'cipherChaining="ChainingModeCBC"',
  ])
    assert.ok(xml.includes(part), part);
  checkContent(await load(file, { password: 'Sécret 🔑' }));
  assert.doesNotMatch(JSON.stringify(book.model), /Sécret|password/i);
});

test('write and writeFile encrypt too, and an empty password writes a plain file', async () => {
  const book = source();
  const chunks = [];
  const sink = new Writable({
    write(chunk, _encoding, done) {
      chunks.push(chunk);
      done();
    },
  });
  const magic = (bytes) => Buffer.from(bytes).subarray(0, 8).toString('hex');
  const folder = await mkdtemp(join(tmpdir(), 'excelts-'));
  try {
    const path = join(folder, 'locked.xlsx');
    await Promise.all([
      book.xlsx.write(sink, { password: 'secret' }),
      book.xlsx.writeFile(path, { password: 'secret' }),
    ]);
    assert.equal(magic(Buffer.concat(chunks)), 'd0cf11e0a1b11ae1');
    assert.equal(magic(await readFile(path)), 'd0cf11e0a1b11ae1');
  } finally {
    await rm(folder, { recursive: true, force: true });
  }
  const plain = await book.xlsx.writeBuffer();
  for (const password of ['', null, undefined])
    assert.deepEqual(await book.xlsx.writeBuffer({ password }), plain);
});

test('writers that cannot encrypt refuse a password', async () => {
  const folder = await mkdtemp(join(tmpdir(), 'excelts-'));
  try {
    const filename = join(folder, 'open.xlsx');
    assert.throws(
      () => new stream.xlsx.WorkbookWriter({ filename, password: 'secret' }),
      TypeError,
    );
    await assert.rejects(access(filename));
    const book = source();
    await assert.rejects(book.csv.writeBuffer({ password: 'secret' }), TypeError);
    await assert.rejects(book.csv.writeFile(filename, { password: 'secret' }), TypeError);
    await assert.rejects(access(filename));
  } finally {
    await rm(folder, { recursive: true, force: true });
  }
  const book = source();
  const model = book.model;
  assert.throws(() => book.xlsx.prepareModel(model, { password: 'secret' }), TypeError);
  for (const password of [5, {}, true])
    await assert.rejects(book.xlsx.writeBuffer({ password }), TypeError);
});

test('large packages survive the round trip through allocation tables of every kind', async () => {
  // Over 7 MB of 512 byte sectors needs DIFAT sectors.
  for (const size of [1, 4088, 4089, 4096, 70000, 8 * 1024 * 1024 + 5]) {
    const data = new Uint8Array(size);
    for (let i = 0; i < size; i++) data[i] = (i * 31 + (i >> 12)) & 255;
    const file = await encryptPackage(data, 'p', 2);
    assert.equal(file.length % 512, 0);
    const back = await decryptPackage(file, 'p', new Budget());
    assert.equal(Buffer.compare(back, data), 0, `size ${size}`);
  }
});

test('a changed package fails the integrity check', async () => {
  const { info, data } = streams(agileSha512());
  for (const at of [0, 8, data.length - 1]) {
    const changed = data.slice();
    changed[at] ^= 1;
    await assert.rejects(
      load(container({ info, data: changed }), { password: 'secret' }),
      failure('ARCHIVE'),
    );
  }
  const without = editXml(agileSha512(), /<dataIntegrity [^>]*\/>/, '');
  await assert.rejects(load(without, { password: 'secret' }), failure('ARCHIVE'));
});

test('other containers and schemes are unsupported', async () => {
  for (const name of ['Workbook', 'Book']) {
    const xls = writeCompound([{ name, data: new Uint8Array(5000) }]);
    await assert.rejects(load(xls, { password: 'secret' }), failure('UNSUPPORTED', /\.xls/));
  }
  const { info, data } = streams(standard());
  const versions = [
    [1, 1],
    [3, 3],
    [5, 5],
  ];
  for (const [major, minor] of versions) {
    const other = info.slice();
    other.set([major, 0, minor, 0]);
    await assert.rejects(load(container({ info: other, data })), failure('UNSUPPORTED'));
  }
  // RC4 in the Standard header.
  const rc4 = info.slice();
  new DataView(rc4.buffer).setUint32(20, 0x6801, true);
  await assert.rejects(load(container({ info: rc4, data })), failure('UNSUPPORTED'));
  for (const [from, to] of [
    [/cipherAlgorithm="AES"/g, 'cipherAlgorithm="RC2"'],
    [/ChainingModeCBC/g, 'ChainingModeCFB'],
    [/SHA512/g, 'MD5'],
    [/keyBits="256"/g, 'keyBits="257"'],
    [/keyBits="256"/g, 'keyBits="0"'],
    [/blockSize="16"/g, 'blockSize="8"'],
    [/keyEncryptor\/password"/g, 'keyEncryptor/certificate"'],
  ])
    await assert.rejects(
      load(editXml(agileSha512(), from, to), { password: 'secret' }),
      failure('UNSUPPORTED'),
      String(to),
    );
});

test('hostile parameters fail within the limits', async () => {
  const password = 'secret';
  for (const spins of ['4294967295', '10000001', '-1', '1.5', 'x'])
    await assert.rejects(
      load(editXml(agileSha512(), /spinCount="7"/, `spinCount="${spins}"`), { password }),
      XlsxReadError,
    );
  const slow = editXml(agileSha512(), /spinCount="7"/, 'spinCount="10000000"');
  await assert.rejects(load(slow, { password, limits: { timeoutMs: 100 } }), {
    limit: 'timeoutMs',
  });
  await assert.rejects(
    load(slow, { password, signal: AbortSignal.timeout(100) }),
    failure('ABORTED'),
  );
  const { info, data } = streams(agileSha512());
  const huge = data.slice();
  new DataView(huge.buffer).setBigUint64(0, 2n ** 62n, true);
  await assert.rejects(load(container({ info, data: huge }), { password }), failure('ARCHIVE'));
  const bomb =
    '<!DOCTYPE e [<!ENTITY a "aaaaaaaaaa"><!ENTITY b "&a;&a;&a;&a;&a;&a;&a;&a;">]><e>&b;</e>';
  for (const xml of [bomb, '<a>'.repeat(100000), '<encryption/>', ''])
    await assert.rejects(
      load(container({ info: Buffer.concat([info.subarray(0, 8), strToU8(xml)]), data }), {
        password,
      }),
      XlsxReadError,
    );
  await assert.rejects(
    load(agileSha512(), { password, limits: { maxInputBytes: 1000 } }),
    failure('LIMIT'),
  );
});

test('a damaged compound file is an XlsxReadError', async () => {
  const file = agileSha512();
  const view = (bytes) => new DataView(bytes.buffer, bytes.byteOffset);
  const password = 'secret';
  // A cut can leave all that is needed. It never gives other content.
  const readsOrFails = async (bytes) => {
    try {
      checkContent(await load(bytes, { password }));
    } catch (error) {
      assert.ok(error instanceof XlsxReadError, `${error}`);
      return true;
    }
    return false;
  };
  let failed = 0;
  for (let length = 8; length < file.length; length += 97)
    if (await readsOrFails(file.slice(0, length))) failed++;
  assert.ok(failed > 40);
  const sector = (id) => (id + 1) * 512;
  const fat = sector(view(file).getUint32(76, true));
  const directory = view(file).getUint32(48, true);
  // A directory chain that returns to itself.
  const loop = file.slice();
  view(loop).setUint32(fat + 4 * directory, directory, true);
  await assert.rejects(load(loop, { password }), failure('ARCHIVE'));
  // A directory tree that returns to the root's first child.
  const cycle = file.slice();
  const child = view(cycle).getUint32(sector(directory) + 76, true);
  view(cycle).setUint32(sector(directory) + 128 * child + 68, child, true);
  await assert.rejects(load(cycle, { password }), failure('ARCHIVE'));
  // Header fields that claim more than the file holds. A field that this file
  // does not need can stay unread.
  for (const offset of [44, 48, 60, 64, 68, 72, 76]) {
    const claim = file.slice();
    view(claim).setUint32(offset, 0x7fffffff, true);
    await readsOrFails(claim);
  }
});

test('flipped bytes give the same content or an XlsxReadError', async () => {
  let seed = 20260101;
  const random = (limit) => {
    seed = (seed * 48271) % 2147483647;
    return seed % limit;
  };
  async function check(file, password, exact) {
    let book;
    try {
      book = await load(file, { password });
    } catch (error) {
      assert.ok(error instanceof XlsxReadError, `${password}: ${error.stack}`);
      return;
    }
    // Standard files have no integrity check.
    if (exact) checkContent(book);
  }
  for (const [fixture, password] of fixtures) {
    const original = fixture();
    // The key of a Standard file takes 50,000 hash rounds, so read those at the same time.
    const slow = fixture === standard;
    const reads = [];
    for (let round = 0; round < (slow ? 6 : 150); round++) {
      const file = original.slice();
      for (let flips = 1 + random(3); flips; flips--) file[random(file.length)] ^= 1 << random(8);
      reads.push(check(file, password, !slow));
      if (!slow) await reads.pop();
    }
    await Promise.all(reads);
  }
});
