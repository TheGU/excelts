import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { mkdtempSync, readdirSync, readlinkSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { Readable } from 'node:stream';
import { after, beforeEach, test } from 'node:test';
import { setTimeout as sleep } from 'node:timers/promises';
import { setFlagsFromString } from 'node:v8';
import { runInNewContext } from 'node:vm';
import { unzipSync, zipSync } from 'fflate';
import { Workbook, stream } from '@thegu/excelts';

// The reader of each test stages its files in an own folder, which shows any leftovers.
const base = mkdtempSync(join(tmpdir(), 'late-sheets-'));
let folder;
beforeEach(() => {
  folder = mkdtempSync(join(base, 'test-'));
  for (const name of ['TMPDIR', 'TEMP', 'TMP']) process.env[name] = folder;
});
after(() => rmSync(base, { recursive: true, force: true }));
const staged = () => readdirSync(folder);
const exitListeners = process.listenerCount('exit');
setFlagsFromString('--expose-gc');
const gc = runInNewContext('gc');

async function until(done) {
  for (let i = 0; i < 200 && !done(); i++) await sleep(10);
  assert.ok(done());
}

const rows = 4000;
async function sample(count = rows, { names = ['One', 'Two', 'Three'], date1904 = false } = {}) {
  const book = new Workbook();
  book.properties.date1904 = date1904;
  for (const name of names) {
    const sheet = book.addWorksheet(name);
    for (let n = 1; n <= count; n++) sheet.addRow([name + n, n, new Date(Date.UTC(2020, 0, n))]);
  }
  return Buffer.from(await book.xlsx.writeBuffer());
}
// Excel and ExcelJS store the sheets before the shared strings. ExcelJS then stages every sheet.
function ordered(bytes, sheetsFirst) {
  const parts = Object.entries(unzipSync(bytes));
  const rank = ([path]) =>
    path.startsWith('xl/worksheets/') ? (sheetsFirst ? 2 : 4) : path.includes('shared') ? 3 : 1;
  return Buffer.from(zipSync(Object.fromEntries(parts.sort((a, b) => rank(a) - rank(b)))));
}
const open = (bytes, options) =>
  new stream.xlsx.WorkbookReader(Readable.from([bytes]), options ?? {});
async function collect(reader) {
  const sheets = [];
  for await (const sheet of reader) sheets.push(sheet);
  return sheets;
}
async function read(sheet) {
  let count = 0,
    last;
  for await (const row of sheet) {
    count++;
    last = row.getCell(1).value;
  }
  return [count, last];
}
const small = await sample(3);
const large = await sample();

test('a sheet chosen in the loop can be read after it', async () => {
  for (const sheetsFirst of [true, false]) {
    const bytes = ordered(large, sheetsFirst);
    for (const stop of [true, false]) {
      let chosen;
      for await (const sheet of open(bytes))
        if (sheet.name === 'Two') {
          chosen = sheet;
          if (stop) break;
        }
      assert.equal(chosen.id, 2);
      assert.deepEqual(await read(chosen), [rows, 'Two' + rows]);
      assert.equal(chosen.dimensions.range, 'A1:C' + rows);
    }
  }
});

test('collected sheets can be read in any order, by events and at the same time', async () => {
  const sheets = await collect(open(large));
  assert.equal(staged().length, 1);
  const seen = [];
  sheets[2].on('row', (row) => seen.push(row.number));
  sheets[2].on('finished', () => seen.push('finished'));
  await sheets[2].read();
  assert.equal(seen.length, rows + 1);
  assert.equal(seen.at(-1), 'finished');
  assert.equal(staged().length, 1);
  assert.deepEqual(await Promise.all([read(sheets[0]), read(sheets[1])]), [
    [rows, 'One' + rows],
    [rows, 'Two' + rows],
  ]);
  // The last read removes the staged file before it ends.
  assert.deepEqual(staged(), []);
  for (const sheet of sheets) await assert.rejects(sheet.read(), /no longer available/);
});

test('moving on leaves unread and unfinished sheets alone', async () => {
  const kept = [];
  let started;
  for await (const sheet of open(large)) {
    if (sheet.name === 'Two') {
      started = sheet[Symbol.asyncIterator]();
      assert.equal((await started.next()).value.number, 1);
    } else if (sheet.name === 'Three') assert.deepEqual(await read(kept[0]), [rows, 'One' + rows]);
    kept.push(sheet);
  }
  assert.deepEqual(await read({ [Symbol.asyncIterator]: () => started }), [rows - 1, 'Two' + rows]);
  assert.deepEqual(await read(kept[2]), [rows, 'Three' + rows]);
  assert.deepEqual(staged(), []);
});

test('a loop that read all its sheets leaves nothing behind', async () => {
  for await (const sheet of open(large)) await read(sheet);
  assert.deepEqual(staged(), []);
  for await (const sheet of open(large)) {
    for await (const _ of sheet) break;
    break;
  }
  assert.deepEqual(staged(), []);
  await open(large).read();
  assert.deepEqual(staged(), []);
  // The sheets that earlier tests skipped can hold their files until they are collected.
  await until(() => {
    gc();
    return process.listenerCount('exit') === exitListeners;
  });
});

test('a kept sheet stays with its own file when the reader is used again', async () => {
  const other = await sample(2, { names: ['Other'], date1904: true });
  const reader = open(small, { styles: 'cache' });
  let first;
  for await (const sheet of reader) {
    first = sheet;
    break;
  }
  await reader.read(Readable.from([other]));
  assert.equal(reader.properties.date1904, true);
  const values = [];
  for await (const row of first) values.push([row.getCell(1).value, row.getCell(3).value]);
  assert.deepEqual(values[2], ['One3', new Date(Date.UTC(2020, 0, 3))]);
  assert.deepEqual(staged(), []);
});

test('late reads count against the limits of the reader', async () => {
  const sheets = await collect(open(small, { limits: { maxRows: 7 } }));
  assert.deepEqual(await read(sheets[0]), [3, 'One3']);
  assert.deepEqual(await read(sheets[1]), [3, 'Two3']);
  await assert.rejects(read(sheets[2]), { code: 'LIMIT', limit: 'maxRows' });
  assert.deepEqual(staged(), []);
});

test('the clock runs in late reads and stands still between them', async (t) => {
  let extra = 0;
  const now = performance.now.bind(performance);
  t.mock.method(performance, 'now', () => now() + extra);
  const minute = 60_000;
  const reader = open(small);
  const sheets = await collect(reader);
  extra += minute;
  let count = 0;
  for await (const _ of sheets[0]) {
    count++;
    extra += 4 * minute;
  }
  extra += 4 * minute;
  assert.equal(count, 3);
  // One slow answer of the file system uses up the five minutes that are left.
  const { iterator } = sheets[1];
  const next = iterator.next.bind(iterator);
  iterator.next = async () => {
    const step = await next();
    extra += 6 * minute;
    return step;
  };
  await assert.rejects(read(sheets[1]), { code: 'LIMIT', limit: 'timeoutMs' });
  await assert.rejects(read(sheets[2]), { code: 'LIMIT', limit: 'timeoutMs' });
});

test('cancelling the reader ends late reads with that reason and removes the file', async () => {
  const cancelled = { name: 'XlsxReadError', code: 'ABORTED' };
  const controller = new AbortController();
  const options = { signal: controller.signal };
  const [first, second, third] = await collect(open(large, options));
  await assert.rejects(async () => {
    for await (const row of first) if (row.number === 2) controller.abort();
  }, cancelled);
  await until(() => !staged().length);
  await assert.rejects(second.read(), cancelled);
  await assert.rejects(read(third), cancelled);

  const during = new AbortController();
  let kept;
  await assert.rejects(async () => {
    for await (const sheet of open(large, { signal: during.signal })) {
      kept = sheet;
      during.abort();
    }
  }, cancelled);
  assert.deepEqual(staged(), []);
  await assert.rejects(kept.read(), cancelled);
});

test('a kept sheet that nobody reads expires with the time limit', async () => {
  const limits = { timeoutMs: 400 };
  const [first, second] = await collect(open(small, { limits }));
  for await (const _ of first) await sleep(150);
  assert.equal(staged().length, 1);
  await until(() => !staged().length);
  await assert.rejects(second.read(), { code: 'LIMIT', limit: 'timeoutMs' });
  // An abandoned read does not hold the file for longer either. The sheet is well above the
  // 400 KB that are read ahead, so it needs the file again.
  const book = new Workbook();
  const numbers = book.addWorksheet('Numbers');
  for (let n = 0; n < 12000; n++) numbers.addRow(Array.from({ length: 10 }, Math.random));
  const [abandoned] = await collect(open(await book.xlsx.writeBuffer(), { limits }));
  const iterator = abandoned[Symbol.asyncIterator]();
  await iterator.next();
  await until(() => !staged().length);
  await assert.rejects(
    async () => {
      while (!(await iterator.next()).done);
    },
    { code: 'LIMIT', limit: 'timeoutMs' },
  );
});

test('skipped sheets and abandoned loops release the file once they are collected', async () => {
  const collected = () => {
    gc();
    return !staged().length;
  };
  await (async () => {
    for await (const sheet of open(large)) if (sheet.name === 'Two') await read(sheet);
  })();
  await until(collected);
  const kept = await (async () => {
    const iterator = open(large)[Symbol.asyncIterator]();
    await iterator.next();
    return (await iterator.next()).value;
  })();
  for (let i = 0; i < 5; i++) {
    gc();
    await sleep(10);
  }
  assert.deepEqual(await read(kept), [rows, 'Two' + rows]);
  await until(collected);
  await (async () => {
    const [sheet] = await collect(open(large));
    await sheet[Symbol.asyncIterator]().next();
  })();
  assert.equal(staged().length, 1);
  await until(collected);
});

test(
  'no handle is open while kept sheets wait',
  { skip: process.platform !== 'linux' },
  async () => {
    const handles = () =>
      readdirSync('/proc/self/fd').filter((fd) => {
        try {
          return readlinkSync('/proc/self/fd/' + fd).startsWith(folder);
        } catch {
          return false;
        }
      });
    const sheets = await collect(open(large));
    assert.deepEqual(handles(), []);
    for (const sheet of sheets) await read(sheet);
    assert.deepEqual(handles(), []);
    assert.deepEqual(staged(), []);
  },
);

test('a kept sheet neither holds the process nor survives it', () => {
  const start = `
    import { Readable } from 'node:stream';
    import { readdirSync } from 'node:fs';
    import { Workbook, stream } from '@thegu/excelts';
    const book = new Workbook();
    for (const name of ['One', 'Two']) book.addWorksheet(name).addRow([name]);
    const bytes = Buffer.from(await book.xlsx.writeBuffer());
    globalThis.kept = [];
    for await (const sheet of new stream.xlsx.WorkbookReader(Readable.from([bytes]))) {
      kept.push(sheet);
      if (process.env.STOP === 'inside') process.exit(3);
    }
    console.log(readdirSync(process.env.TMPDIR).length);
    if (process.env.STOP === 'failure') throw new Error('stop');
  `;
  for (const [STOP, status] of [
    ['', 0],
    ['inside', 3],
    ['failure', 1],
  ]) {
    const child = spawnSync(process.execPath, ['--input-type=module', '-e', start], {
      cwd: new URL('..', import.meta.url),
      env: { ...process.env, STOP },
      timeout: 60_000,
    });
    assert.equal(child.signal, null);
    assert.equal(child.status, status, child.stderr.toString());
    assert.equal(child.stdout.toString(), STOP === 'inside' ? '' : '1\n');
    assert.deepEqual(staged(), []);
  }
});
