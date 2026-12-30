// The streaming reader on the browser platform, run from the browser script.
import assert from 'node:assert/strict';
import test from 'node:test';
import { openAsBlob } from 'node:fs';
import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import * as ExcelTS from '@thegu/excelts';
import { browserScript } from './browser-vm.mjs';

const browser = browserScript('dist/excelts.min.js').api;
const platforms = [
  ['node', ExcelTS],
  ['browser', browser],
];

async function file(rows = 500) {
  const book = new ExcelTS.Workbook();
  for (const name of ['One', 'Two']) {
    const sheet = book.addWorksheet(name);
    for (let row = 1; row <= rows; row++) sheet.addRow([name + row, row]);
  }
  return book.xlsx.writeBuffer({ useSharedStrings: true });
}
function pieces(bytes, size = 700) {
  let at = 0;
  const source = {
    pulls: 0,
    cancelled: false,
    stream: new ReadableStream(
      {
        pull(controller) {
          source.pulls++;
          if (at >= bytes.length) return controller.close();
          controller.enqueue(new Uint8Array(bytes.subarray(at, (at += size))));
        },
        cancel() {
          source.cancelled = true;
        },
      },
      { highWaterMark: 0 },
    ),
  };
  return source;
}
async function* chunks(bytes) {
  // One buffer for every chunk, as some producers do.
  const shared = new Uint8Array(1024);
  for (let at = 0; at < bytes.length; at += shared.length) {
    const part = bytes.subarray(at, at + shared.length);
    shared.set(part);
    yield shared.subarray(0, part.length);
  }
}
const inputs = {
  Blob: (bytes) => new Blob([bytes]),
  ReadableStream: (bytes) => pieces(bytes).stream,
  'reader only': (bytes) => {
    const { stream } = pieces(bytes);
    return { getReader: () => stream.getReader() };
  },
  'async iterable': chunks,
};
async function rows(api, input) {
  const result = [];
  for await (const sheet of new api.stream.xlsx.WorkbookReader(input))
    for await (const row of sheet) result.push([sheet.name, row.getCell(1).value, row.number]);
  return result;
}

for (const [platform, api] of platforms)
  for (const [kind, make] of Object.entries(inputs))
    test(`${platform} reads rows from a ${kind}`, async () => {
      const result = await rows(api, make(await file()));
      assert.equal(result.length, 1000);
      assert.deepEqual(result[0], ['One', 'One1', 1]);
      assert.deepEqual(result.at(-1), ['Two', 'Two500', 500]);
    });

// The order of every event, with listeners added and removed in several ways.
async function events(api, bytes) {
  const log = [];
  const reader = new api.stream.xlsx.WorkbookReader(new Blob([bytes]), {
    worksheets: 'emit',
    entries: 'emit',
    sharedStrings: 'emit',
  });
  reader.on('newListener', (name) => log.push('new ' + String(name)));
  reader.on('removeListener', (name) => log.push('removed ' + String(name)));
  const second = () => log.push('second');
  const never = () => log.push('never');
  reader.on('entry', (entry) => log.push('entry ' + entry.type));
  reader.prependListener('entry', second);
  reader.once('shared-strings', () => log.push('first string'));
  reader.prependOnceListener('end', () => log.push('end once'));
  reader.on('entry', never);
  reader.off('entry', never);
  assert.equal(reader.listenerCount('entry'), 2);
  assert.equal(reader.listenerCount('entry', second), 1);
  assert.equal(reader.listeners('entry')[0], second);
  assert.equal(reader.listeners('shared-strings').length, 1);
  reader.on('worksheet', (sheet) => {
    let count = 0;
    sheet.on('row', () => count++);
    sheet.on('finished', () => log.push(`${sheet.name} ${count}`));
    log.push('worksheet');
  });
  const done = new Promise((resolve, reject) => {
    reader.on('end', () => log.push('end'));
    reader.on('finished', resolve);
    reader.on('error', reject);
  });
  await reader.read();
  await done;
  log.push(reader.eventNames().map(String).join());
  reader.removeAllListeners('entry');
  reader.removeAllListeners();
  log.push('left ' + reader.eventNames().length);
  return log;
}

test('events arrive in the same order in both runtimes', async () => {
  const bytes = await file(3);
  const expected = await events(ExcelTS, bytes);
  assert.ok(expected.includes('Two 3'), expected.join('\n'));
  assert.deepEqual(await events(browser, bytes), expected);
});

for (const [platform, api] of platforms)
  test(`${platform} reports errors and listener mistakes`, async () => {
    const broken = new api.stream.xlsx.WorkbookReader(new Blob(['not a zip']));
    const seen = [];
    broken.on('error', (error) => seen.push(error.code));
    broken.on('end', () => seen.push('end'));
    await broken.read();
    assert.deepEqual(seen, ['ARCHIVE']);
    broken.removeAllListeners();
    assert.equal(broken.emit('unheard'), false);
    const failure = new Error('nobody listens');
    assert.throws(() => broken.emit('error', failure), failure);
    assert.throws(() => broken.on('end', 'no function'), { name: 'TypeError' });
    assert.throws(() => broken.setMaxListeners(-1), { name: 'RangeError' });
    assert.equal(broken.setMaxListeners(3).getMaxListeners(), 3);
    await assert.rejects(rows(api, 42), /Could not recognise input/);
  });

test('a Blob is read in place, without a temporary file', async () => {
  const folder = await mkdtemp(join(tmpdir(), 'excelts-'));
  const before = process.env.TMPDIR;
  try {
    const path = join(folder, 'input.xlsx');
    await writeFile(path, await file(3));
    const blob = await openAsBlob(path);
    process.env.TMPDIR = join(folder, 'missing');
    assert.equal((await rows(ExcelTS, blob)).length, 6);
    await assert.rejects(rows(ExcelTS, chunks(await file(1))), { code: 'ENOENT' });
  } finally {
    if (before === undefined) delete process.env.TMPDIR;
    else process.env.TMPDIR = before;
    await rm(folder, { recursive: true, force: true });
  }
});

for (const [platform, api] of platforms)
  test(`${platform} counts maxInputBytes while it reads`, async () => {
    const bytes = await file();
    const limits = { maxInputBytes: 2000 };
    const source = pieces(bytes, 500);
    for (const input of [new Blob([bytes]), source.stream]) {
      const reader = new api.stream.xlsx.WorkbookReader(input, { limits });
      await assert.rejects(reader[Symbol.asyncIterator]().next(), {
        code: 'LIMIT',
        limit: 'maxInputBytes',
      });
    }
    // It stopped there and did not read the rest.
    assert.ok(source.pulls < 8, String(source.pulls));
  });

for (const [platform, api] of platforms)
  test(`${platform} cancels a stalled stream`, async () => {
    let cancelled = false;
    const stalled = new ReadableStream({
      cancel() {
        cancelled = true;
      },
    });
    const abort = new AbortController();
    setTimeout(() => abort.abort(), 50);
    const reader = new api.stream.xlsx.WorkbookReader(stalled, { signal: abort.signal });
    await assert.rejects(reader[Symbol.asyncIterator]().next(), { code: 'ABORTED' });
    assert.equal(cancelled, true);
    assert.equal(stalled.locked, false);
  });

// Such as a file on a network drive.
for (const [platform, api] of platforms)
  test(`${platform} does not wait forever for a Blob`, async () => {
    const blob = {
      size: 1000,
      slice: () => ({ arrayBuffer: () => new Promise(() => {}) }),
      arrayBuffer: () => new Promise(() => {}),
    };
    const first = (options) =>
      new api.stream.xlsx.WorkbookReader(blob, options)[Symbol.asyncIterator]().next();
    await assert.rejects(first({ limits: { timeoutMs: 50 } }), {
      code: 'LIMIT',
      limit: 'timeoutMs',
    });
    const abort = new AbortController();
    setTimeout(() => abort.abort(), 50);
    await assert.rejects(first({ signal: abort.signal }), { code: 'ABORTED' });
  });

for (const [platform, api] of platforms)
  test(`${platform} rejects a stream whose chunks are no bytes`, async () => {
    for (const chunk of [undefined, null, '', 0]) {
      const stream = new ReadableStream({
        start(controller) {
          controller.enqueue(chunk);
          controller.close();
        },
      });
      await assert.rejects(rows(api, stream), /chunks must be Uint8Array/);
      assert.equal(stream.locked, false);
    }
  });

test('the browser reader takes no path', async () => {
  await assert.rejects(rows(browser, 'report.xlsx'), /requires Node/);
});
