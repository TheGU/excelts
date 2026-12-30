import assert from 'node:assert/strict';
import { setImmediate as tick } from 'node:timers/promises';
import { Stream } from 'node:stream';
import test from 'node:test';
import { Workbook, stream } from '@thegu/excelts';

const xml =
  '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
  '<cols><col min="1" max="2" width="17"/></cols><sheetData>' +
  '<row r="3"><c r="A3" t="inlineStr"><is><t>東京</t></is></c><c r="B3"><v>7</v></c></row>' +
  '<row r="4"><c r="A4"><v>42</v></c></row></sheetData>' +
  '<hyperlinks><hyperlink ref="A3" r:id="rId1"/><hyperlink ref="A4" r:id="rId2"/></hyperlinks></worksheet>';
function direct(
  options,
  source = (async function* () {
    yield xml;
  })(),
  key = 'iterator',
) {
  return new stream.xlsx.WorksheetReader({
    workbook: new Workbook(),
    id: 1,
    [key]: source,
    options,
  });
}

test('disabled worksheet and link reads finish without opening even a stalled source', async () => {
  for (const options of [
    {},
    { worksheets: 'ignore' },
    { worksheets: 'ignore', hyperlinks: 'ignore' },
  ]) {
    let opens = 0;
    const source = {
      async *[Symbol.asyncIterator]() {
        opens++;
        throw new Error('must stay closed');
      },
    };
    const reader = direct(options, source);
    const events = [];
    reader.on('row', () => events.push('row'));
    reader.on('finished', () => events.push('finished'));
    await reader.read();
    assert.deepEqual(events, ['finished']);
    assert.equal(opens, 0);
    await assert.rejects(reader.read(), /no longer available/);
    const legacy = Object.assign(new Stream(), {
      readable: true,
      pipe() {
        throw new Error('unexpected pipe');
      },
    });
    await direct({ ...options, worksheets: 'ignore' }, legacy, 'entry').read();
    assert.deepEqual(legacy.eventNames(), []);
  }
});

test('direct entry defaults to rows, explicit ignore works on both inputs', async () => {
  for (const [key, options, expected] of [
    ['entry', {}, [3, 4]],
    ['iterator', {}, []],
    ['iterator', { worksheets: 'emit' }, [3, 4]],
    ['entry', { worksheets: 'ignore' }, []],
    ['iterator', { worksheets: 'ignore' }, []],
  ]) {
    const reader = direct(options, undefined, key);
    const numbers = [];
    for await (const row of reader) numbers.push(row.number);
    assert.deepEqual(numbers, expected);
  }
});

for (const hyperlinks of ['cache', 'emit']) {
  test(
    hyperlinks + ' hyperlinks without interpreting worksheet values or column formatting',
    async () => {
      const ignored = xml
        .replace('<v>42</v>', '<v>not numeric</v>')
        .replace('width="17"', 'width="bad"');
      for (const key of ['iterator', 'entry']) {
        const reader = direct(
          { worksheets: 'ignore', hyperlinks },
          (async function* () {
            yield ignored;
          })(),
          key,
        );
        const events = [];
        for await (const batch of reader.parse()) events.push(...batch);
        const links = [
          { ref: 'A3', rId: 'rId1' },
          { ref: 'A4', rId: 'rId2' },
        ];
        assert.deepEqual(
          events,
          hyperlinks === 'emit' ? links.map((value) => ({ eventType: 'hyperlink', value })) : [],
        );
        if (hyperlinks === 'cache') assert.deepEqual(Object.values(reader.hyperlinks), links);
        else assert.equal(reader.hyperlinks, undefined);
        assert.equal(reader.dimensions.bottom, 1);
        assert.equal(reader.columns.length, 0);
      }
    },
  );
}

test('link-only reads enforce byte, XML and record budgets even for discarded rows', async () => {
  for (const limit of [
    'maxInputBytes',
    'maxEntryBytes',
    'maxExpandedBytes',
    'maxRows',
    'maxCells',
    'maxColumns',
    'maxRelationships',
    'maxElements',
  ]) {
    const reader = direct({ worksheets: 'ignore', hyperlinks: 'cache', limits: { [limit]: 1 } });
    await assert.rejects(reader.read(), { code: 'LIMIT', limit });
  }
  const malformed = direct(
    { worksheets: 'ignore', hyperlinks: 'emit' },
    (async function* () {
      yield xml.slice(0, -5);
    })(),
  );
  await assert.rejects(malformed.read(), { code: 'XML' });
});

test('direct link events stop on cancellation and release the legacy source', async () => {
  const source = Object.assign(new Stream(), { readable: true });
  const controller = new AbortController();
  const reader = direct(
    { worksheets: 'ignore', hyperlinks: 'emit', signal: controller.signal },
    source,
  );
  const events = [];
  reader.on('row', () => events.push('row'));
  reader.on('hyperlink', ({ ref }) => {
    events.push(ref);
    controller.abort();
  });
  reader.on('finished', () => events.push('finished'));
  const pending = reader.read();
  source.emit('data', Buffer.from(xml));
  await assert.rejects(pending, { code: 'ABORTED' });
  await tick();
  assert.deepEqual(events, ['A3']);
  assert.deepEqual(source.eventNames(), []);
});

test('direct XML selection is captured once at parse start', async () => {
  let rowReads = 0;
  let linkReads = 0;
  let rowMode = 'emit',
    linkMode = 'ignore';
  const options = {
    get worksheets() {
      rowReads++;
      return rowMode;
    },
    get hyperlinks() {
      linkReads++;
      return linkMode;
    },
  };
  const source = (async function* () {
    rowMode = 'emit';
    linkMode = 'ignore';
    yield xml;
  })();
  const reader = direct(options, source);
  rowMode = 'ignore';
  linkMode = 'cache';
  const events = [];
  reader.on('row', () => events.push('row'));
  await reader.read();
  assert.deepEqual(events, []);
  assert.deepEqual(Object.keys(reader.hyperlinks), ['A3', 'A4']);
  assert.deepEqual([rowReads, linkReads], [1, 1]);
});

test('link caches are created when parsing begins and remain absent in event mode', async () => {
  const reader = direct({ worksheets: 'ignore', hyperlinks: 'cache' });
  assert.equal(reader.hyperlinks, undefined);
  await reader.read();
  assert.deepEqual(Object.keys(reader.hyperlinks), ['A3', 'A4']);
  const noLinks = direct({ worksheets: 'ignore', hyperlinks: 'emit' });
  await noLinks.read();
  assert.equal(noLinks.hyperlinks, undefined);
  const neverOpened = direct({ worksheets: 'ignore', signal: AbortSignal.abort() });
  await assert.rejects(neverOpened.read(), { code: 'ABORTED' });
});
