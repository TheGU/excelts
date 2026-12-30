import assert from 'node:assert/strict';
import test from 'node:test';
import { createHash } from 'node:crypto';
import { Workbook, stream } from '@thegu/excelts';
import { unzipSync, strFromU8, strToU8, zipSync } from 'fflate';

const path = 'xl/worksheets/sheet1.xml';
const xml = (bytes) => strFromU8(unzipSync(bytes)[path]);
test('worksheet permissions encode denied actions and preserve unprotected sheets', async () => {
  const w = new Workbook(),
    s = w.addWorksheet();
  const flags = {
    selectLockedCells: false,
    selectUnlockedCells: false,
    objects: false,
    scenarios: false,
    formatCells: true,
    formatRows: true,
    formatColumns: true,
    insertRows: true,
    insertColumns: true,
    insertHyperlinks: true,
    deleteRows: true,
    deleteColumns: true,
    sort: true,
    autoFilter: true,
    pivotTables: true,
  };
  await s.protect('', flags);
  const bytes = await w.xlsx.writeBuffer();
  assert.match(xml(bytes), /<sheetProtection sheet="1"/);
  for (const [key, value] of Object.entries(flags))
    assert.match(xml(bytes), new RegExp(key + '="' + Number(!value) + '"'));
  assert.doesNotMatch(xml(bytes), /hashValue|saltValue|spinCount/);
  const copy = await new Workbook().xlsx.load(bytes);
  const sheet = copy.getWorksheet();
  assert.deepEqual(sheet.sheetProtection, { sheet: true, ...flags });
  sheet.unprotect();
  assert.equal(sheet.sheetProtection, null);
  assert.doesNotMatch(xml(await copy.xlsx.writeBuffer()), /sheetProtection/);
});
test('password protection uses the OOXML UTF-16LE encoding, fresh salt and exact spin count', async () => {
  const w = new Workbook(),
    s = w.addWorksheet();
  const password = 'Sample 李🌱';
  await s.protect(password, { spinCount: 3, sort: true });
  const bytes = await w.xlsx.writeBuffer();
  assert.ok(!xml(bytes).includes(password));
  const original = s.sheetProtection;
  const salt = Buffer.from(original.saltValue, 'base64');
  assert.equal(salt.length, 16);
  let expected = createHash('sha512').update(salt).update(password, 'utf16le').digest();
  for (let i = 0; i < 3; i++) {
    const round = Buffer.alloc(4);
    round.writeUInt32LE(i);
    expected = createHash('sha512').update(expected).update(round).digest();
  }
  assert.equal(original.hashValue, expected.toString('base64'));
  const copy = await new Workbook().xlsx.load(bytes);
  assert.deepEqual(copy.getWorksheet().sheetProtection, original);
  await s.protect(password, { spinCount: 3 });
  assert.notEqual(s.sheetProtection.saltValue, original.saltValue);
});
test('invalid settings preserve the original protection and unprotect cancels a pending operation', async () => {
  const w = new Workbook(),
    s = w.addWorksheet();
  await s.protect('');
  const initial = s.sheetProtection;
  for (const options of [{ spinCount: 1e8 }, { sort: 2 }]) {
    await assert.rejects(s.protect('sample', options));
    assert.equal(s.sheetProtection, initial);
  }
  const writing = s.protect('synthetic', { spinCount: 10 });
  s.unprotect();
  await writing;
  assert.equal(s.sheetProtection, null);
});
test('import preserves legacy marks and incomplete modern metadata without hashing', async () => {
  const w = new Workbook(),
    s = w.addWorksheet();
  await s.protect('');
  const parts = unzipSync(await w.xlsx.writeBuffer());
  const original = strFromU8(parts[path]);
  parts[path] = strToU8(original.replace('<sheetProtection ', '<sheetProtection password="BEEF" '));
  const copy = await new Workbook().xlsx.load(zipSync(parts));
  assert.match(xml(await copy.xlsx.writeBuffer()), /password="BEEF"/);
  parts[path] = strToU8(
    original.replace('<sheetProtection ', '<sheetProtection algorithmName="SHA-512" '),
  );
  const incomplete = (await new Workbook().xlsx.load(zipSync(parts))).getWorksheet();
  assert.equal(incomplete.sheetProtection.sheet, true);
  assert.equal(incomplete.sheetProtection.hashValue, undefined);
});

test('rejected protection requests leave a pending valid request in force', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet();
  const pending = sheet.protect('Sample', { spinCount: 5, sort: true });
  await assert.rejects(sheet.protect('Invalid', { sort: 2 }), TypeError);
  await assert.rejects(sheet.protect('Invalid', { spinCount: 1e8 }), RangeError);
  await assert.rejects(sheet.protect(42, {}), TypeError);
  await pending;
  assert.equal(sheet.sheetProtection?.sort, true);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(copy.getWorksheet().sheetProtection.sort, true);
});

test('the latest valid protection request wins and reads each setting once', async () => {
  const sheet = new Workbook().addWorksheet();
  const first = sheet.protect('Sample', { spinCount: 5, sort: true });
  let reads = 0;
  const latest = sheet.protect('Sample', {
    get spinCount() {
      reads++;
      return 3;
    },
    formatCells: true,
  });
  await Promise.all([first, latest]);
  assert.equal(reads, 1);
  assert.equal(sheet.sheetProtection.spinCount, 3);
  assert.equal(sheet.sheetProtection.formatCells, true);
  assert.equal(sheet.sheetProtection.sort, undefined);
});

test('writers wait for a password hash that protect() has not finished', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Locked');
  const pending = sheet.protect('secret', { spinCount: 3 });
  const bytes = await book.xlsx.writeBuffer();
  await pending;
  const copy = await new Workbook().xlsx.load(bytes);
  assert.equal(copy.getWorksheet().sheetProtection.spinCount, 3);
  assert.equal(copy.getWorksheet().sheetProtection.hashValue, sheet.sheetProtection.hashValue);

  for (const commitSheet of [false, true]) {
    const writer = new stream.xlsx.WorkbookWriter();
    const target = writer.addWorksheet('Locked');
    target.addRow(['readonly']);
    target.protect('secret', { spinCount: 3 });
    if (commitSheet) {
      target.commit();
      // A request after the commit cannot strip the committed password.
      target.protect('other', { spinCount: 9 });
    }
    await writer.commit();
    const saved = await new Workbook().xlsx.load(writer.stream.read());
    assert.equal(saved.getWorksheet().sheetProtection.spinCount, 3);
  }
});

// 100,000 calls of Web Crypto take seconds.
test('Node hashes the rounds of a password itself and lets other work run', async (context) => {
  const digest = context.mock.method(crypto.subtle, 'digest');
  const sheet = new Workbook().addWorksheet();
  let turns = 0;
  const timer = setInterval(() => turns++, 1);
  await sheet.protect('secret');
  clearInterval(timer);
  assert.equal(sheet.sheetProtection.spinCount, 100000);
  assert.ok(digest.mock.callCount() < 10, digest.mock.callCount() + ' calls');
  assert.ok(turns > 5, turns + ' turns');
});

test('a failed password hash rejects both protect and the waiting write', async (context) => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const failure = new Error('digest unavailable');
  context.mock.method(crypto.subtle, 'digest', async () => {
    throw failure;
  });
  const rejected = assert.rejects(sheet.protect('secret'), failure);
  await assert.rejects(book.xlsx.writeBuffer(), failure);
  await rejected;
  // The failed request leaves the sheet writable and unprotected.
  await book.xlsx.writeBuffer();
  assert.equal(sheet.sheetProtection, null);
});

test('both arguments of protect are optional', async () => {
  const written = async (...args) => {
    const book = new Workbook();
    const sheet = book.addWorksheet('Data');
    await sheet.protect(...args);
    assert.deepEqual(sheet.sheetProtection, { sheet: true, ...args[1] });
    const xml = strFromU8(unzipSync(await book.xlsx.writeBuffer())[path]);
    return /<sheetProtection [^>]*>/.exec(xml)[0];
  };
  const plain = await written();
  assert.match(plain, / sheet="1"/);
  assert.doesNotMatch(plain, /hashValue|password/);
  assert.equal(await written(''), plain);
  assert.match(await written(undefined, { sort: true }), / sort="0"/);
});

test('unusable verifiers are dropped on import so the loaded model stays restorable', async () => {
  const book = new Workbook();
  await book.addWorksheet('Data').protect('');
  const parts = unzipSync(await book.xlsx.writeBuffer());
  const original = strFromU8(parts[path]);
  const load = async (attributes) => {
    parts[path] = strToU8(
      original.replace('<sheetProtection ', `<sheetProtection ${attributes} objects="1" `),
    );
    const loaded = await new Workbook().xlsx.load(zipSync(parts));
    const restored = new Workbook();
    restored.model = loaded.model;
    const { sheet, objects, ...verifier } = restored.getWorksheet().sheetProtection;
    assert.deepEqual([sheet, objects], [true, false], attributes);
    return verifier;
  };
  const salt = Buffer.alloc(16, 1).toString('base64');
  const hash = Buffer.alloc(64, 2).toString('base64');
  const modern = `algorithmName="SHA-512" hashValue="${hash}" saltValue="${salt}" spinCount="7"`;
  const valid = { algorithmName: 'SHA-512', hashValue: hash, saltValue: salt, spinCount: 7 };
  assert.deepEqual(await load(modern), valid);
  assert.deepEqual(await load('password="BEEF"'), { password: 'BEEF' });
  for (const unusable of [
    'password="ZZZZ!"',
    'password="ABCDE"',
    'algorithmName="SHA-512" hashValue="AAAA" saltValue="AAAA" spinCount="7"',
    'algorithmName="SHA-512" hashValue="AAAA"',
    modern.replace('SHA-512', 'MD5'),
    modern.replace(salt, 'not base64!'),
    modern.replace('spinCount="7"', 'spinCount="-1"'),
  ])
    assert.deepEqual(
      Object.keys(await load(unusable)).filter((key) => key !== 'spinCount'),
      [],
    );
  // A valid hash outlives an unusable legacy verifier beside it.
  assert.deepEqual(await load(`password="ZZ" ${modern}`), valid);
});

test('a request rounds its spin count and can leave the sheet unprotected, as ExcelJS does', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet();
  for (const [given, used] of [
    [10.4, 10],
    [-1, 0],
  ]) {
    await sheet.protect('secret', { spinCount: given });
    assert.equal(sheet.sheetProtection.spinCount, used);
  }
  for (const spinCount of [NaN, Infinity, 'many']) {
    await sheet.protect('secret', { spinCount });
    assert.equal(sheet.sheetProtection.spinCount, 100000);
  }
  for (const password of ['', 'secret']) {
    await sheet.protect(password, { sheet: false, spinCount: 2 });
    assert.equal(sheet.sheetProtection.sheet, false);
    const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
    assert.deepEqual(copy.getWorksheet().sheetProtection, sheet.sheetProtection);
  }
});
