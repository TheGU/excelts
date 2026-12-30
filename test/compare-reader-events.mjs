#!/usr/bin/env node
// Paired EventEmitter behavior probe for streaming XLSX readers.
// Usage: node test/compare-reader-events.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import {
  EventEmitter,
  captureRejectionSymbol,
  errorMonitor,
  getEventListeners,
  getMaxListeners,
  listenerCount,
  on,
  once,
  setMaxListeners,
} from 'node:events';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { Readable } from 'node:stream';
import { setImmediate } from 'node:timers/promises';
import { unzipSync, zipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const refPath = process.argv.find((arg, i) => i > 1 && arg !== '--reference');
if (!refPath) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(refPath, 'package.json'));
const ExcelJS = requireRef('exceljs');
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');

const original = await (async () => {
  const wb = new ExcelJS.Workbook();
  wb.addWorksheet('Events').addRow(['event row']);
  return wb.xlsx.writeBuffer();
})();

// ExcelJS can reach _parseWorksheet without a model when workbook.xml is last.
// Isolate the event contract from that timing issue. Keep the original input
// under test on ExcelTS so both entry orders still have coverage.
const parts = unzipSync(original);
const ordered = Buffer.from(zipSync({ 'xl/workbook.xml': parts['xl/workbook.xml'], ...parts }));

async function listenerProbe(target) {
  target.setMaxListeners(8);
  const calls = [];
  function first(value) {
    calls.push(['first', this === target, value]);
  }
  function middle(value) {
    calls.push(['middle', this === target, value]);
  }
  function last(value) {
    calls.push(['last', this === target, value]);
  }
  target.on('custom-probe', first);
  target.on('custom-probe', middle);
  target.prependListener('custom-probe', last);
  const describe = (f) =>
    f === first ? 'first' : f === middle ? 'middle' : f === last ? 'last' : 'other';
  const staticBefore = {
    limit: getMaxListeners(target),
    count: listenerCount(target, 'custom-probe'),
    listeners: getEventListeners(target, 'custom-probe').map(describe),
  };
  setMaxListeners(0, target);
  const staticAfterSet = getMaxListeners(target);
  const registered = {
    count: target.listenerCount('custom-probe'),
    names: target.eventNames().map(String),
    listeners: target.listeners('custom-probe').map(describe),
    raw: target.rawListeners('custom-probe').map((f) => (f.listener ? 'wrapper' : 'plain')),
    limit: target.getMaxListeners(),
  };
  target.emit('custom-probe', 1);
  const onceResult = once(target, 'static-once');
  target.emit('static-once', 'value');
  const onceValue = await onceResult;
  const iterator = on(target, 'static-on');
  target.emit('static-on', 'first');
  target.emit('static-on', 'second');
  const iteratorValues = [await iterator.next(), await iterator.next()];
  await iterator.return();
  target.once('custom-probe', function once(value) {
    calls.push(['once', this === target, value]);
  });
  target.prependOnceListener('custom-probe', function prependOnce(value) {
    calls.push(['prependOnce', this === target, value]);
  });
  const raw = target.rawListeners('custom-probe');
  assert.equal(raw[0].listener.name, 'prependOnce');
  assert.equal(raw[1], last);
  assert.equal(raw.at(-1).listener.name, 'once');
  target.emit('custom-probe', 2);
  target.removeListener('custom-probe', middle);
  const removed = {
    count: target.listenerCount('custom-probe'),
    names: target.eventNames().map(String),
  };
  target.removeAllListeners('custom-probe');
  return {
    registered,
    staticBefore,
    staticAfterSet,
    onceValue,
    iteratorValues,
    calls,
    removed,
    finalCount: target.listenerCount('custom-probe'),
  };
}

async function rejectionProbe(Reader, data) {
  const previous = EventEmitter.captureRejections;
  let reader;
  try {
    EventEmitter.captureRejections = true;
    reader = new Reader(Readable.from([data]), {});
  } finally {
    EventEmitter.captureRejections = previous;
  }
  const calls = [];
  reader.on(errorMonitor, (error) => calls.push(['monitor', error.message]));
  reader.on('error', (error) => calls.push(['error', error.message]));
  reader.on('custom', async () => {
    throw new Error('listener');
  });
  reader.emit('custom');
  await setImmediate();
  reader[captureRejectionSymbol] = function (error, name, value) {
    calls.push(['capture', this === reader, error.message, name, value]);
  };
  reader.emit('custom', 42);
  await setImmediate();
  return calls;
}

async function probe(lib, data) {
  const Reader = lib.stream.xlsx.WorkbookReader;
  const options = { styles: 'cache', sharedStrings: 'cache', hyperlinks: 'cache' };
  const fresh = new Reader(Readable.from([data]), options);
  const custom = await listenerProbe(fresh);
  const actualReader = new Reader(Readable.from([data]), options);
  const emitted = [];
  let sheetProbe;
  actualReader.on('worksheet', function (sheet) {
    emitted.push(['worksheet', this === actualReader, sheet.name]);
    sheetProbe = listenerProbe(sheet);
    sheet.on('row', function (row) {
      emitted.push(['row', this === sheet, row.number]);
    });
  });
  await actualReader.read();
  assert.ok(sheetProbe);
  sheetProbe = await sheetProbe;
  assert.deepEqual(emitted, [
    ['worksheet', true, 'Events'],
    ['row', true, 1],
  ]);
  return { custom, emitted, sheetProbe, rejections: await rejectionProbe(Reader, data) };
}
const ref = await probe(ExcelJS, ordered);
if (referenceOnly) console.log(JSON.stringify(ref, null, 2));
if (!referenceOnly) {
  const ExcelTS = await import('@thegu/excelts');
  assert.deepEqual(await probe(ExcelTS, ordered), ref);
  assert.deepEqual(await probe(ExcelTS, original), ref);
  console.log(
    'ExcelTS reader event registration, introspection and emitted receivers match ExcelJS',
  );
}
