import assert from 'node:assert/strict';
import test from 'node:test';
import { Readable } from 'node:stream';
import sax from 'sax';
import { Workbook, stream } from '@thegu/excelts';
import { Budget } from '../lib/xlsx/reader/budget.js';
import { xmlDecoder } from '../lib/xlsx/reader/xml.js';
import { spreadsheet } from '../lib/xlsx/xml.js';

const wrap = (rows) =>
  `<worksheet xmlns="${spreadsheet}"><sheetData>${rows}</sheetData></worksheet>`;
const first = '<c r="A1"><v>-1.23E+4</v></c>';
const second = '<c r="B1" s="0" t="b"><v>1</v></c>';
const shared = '<c r="C1" t="s"><v>42</v></c>';
const row = `<row r="1">${first}${second}${shared}</row>`;

async function values(xml, options = {}) {
  const sheet = new stream.xlsx.WorksheetReader({
    workbook: new Workbook(),
    id: 1,
    entry: Readable.from([Buffer.from(xml)]),
    options,
  });
  const rows = [];
  for await (const item of sheet) rows.push(item.values.slice(1));
  return rows;
}

test('streamed scalar cells avoid repeated SAX tokenization while formulas still use it', async (t) => {
  const write = t.mock.method(sax.SAXParser.prototype, 'write');
  const formula = '<c r="D1"><f>A1+1</f><v>-12299</v></c>';
  assert.deepEqual(await values(wrap(row.replace('</row>', formula + '</row>'))), [
    [-12300, true, { sharedString: 42 }, { formula: 'A1+1', result: -12299 }],
  ]);
  const markup = write.mock.calls.map((call) => call.arguments[0]).join('');
  assert.ok(markup.includes(formula));
  for (const cell of [first, second, shared]) assert.ok(!markup.includes(cell), cell);
});

test('the XML tree agrees with SAX at every byte split, including around foreign markup', () => {
  const strict = 'http://purl.oclc.org/ooxml/spreadsheetml/main';
  const xml = wrap(
    row +
      `<row xmlns="${strict}">${first}<c><v>42</v></c>${second}</row>` +
      `<row><!--${first}--><![CDATA[梅${second}]]><?pi ${shared}?>${first}</row>` +
      `<row><other xmlns="else">${first}</other>${second}</row>` +
      `<x:row xmlns:x="${spreadsheet}" xmlns="else">${first}</x:row>` +
      `<row xmlns="else">${second}</row><row/>${shared}` +
      `<row><c r="A1" t="str"><v>a&amp;b</v></c>${second}</row>`,
  );
  const bytes = Buffer.from(xml);
  const reference = xmlDecoder(new Budget());
  reference.write(bytes);
  const expected = reference.finish();
  for (let i = 0; i <= bytes.length; i++) {
    const decoder = xmlDecoder(new Budget(), () => false);
    decoder.write(bytes.subarray(0, i));
    decoder.write(bytes.subarray(i));
    assert.deepEqual(decoder.finish(), expected, 'byte ' + i);
  }
});

test('scalar cells charge all XML and worksheet limits exactly', async () => {
  const xml = wrap(row);
  const limits = {
    maxDepth: 5,
    maxElements: 9,
    maxAttributes: 3,
    maxText: spreadsheet.length + '1A1-1.23E+4B10b1C1s42'.length,
    maxCells: 3,
  };
  assert.deepEqual(await values(xml, { limits }), [[-12300, true, { sharedString: 42 }]]);
  for (const [limit, value] of Object.entries(limits))
    await assert.rejects(values(xml, { limits: { [limit]: value - 1 } }), { code: 'LIMIT', limit });
});

test('invalid markup and data between ordinary cells still fail', async () => {
  for (const bad of [
    '<c r="D1" r="D1"><v>5</v></c>',
    '<c r="D1"><v>1</c>',
    '<c r="D1"><v>&unknown;</v></c>',
    '<x:c r="D1"><v>1</v></x:c>',
    '<c r="D1"><v>\u0001</v></c>',
    '</row></sheetData></worksheet>',
  ])
    await assert.rejects(values(wrap(`<row r="1">${first}${bad}${second}</row>`)), { code: 'XML' });
  for (const bad of ['<c r="D1" t="b"><v>2</v></c>', '<c r="D2"><v>5</v></c>'])
    await assert.rejects(values(wrap(`<row r="1">${first}${bad}${second}</row>`)), {
      code: 'DATA',
    });
});

test('document loads count discarded cells and leave the prior workbook intact on a limit', async () => {
  const source = new Workbook();
  const data = source.addWorksheet('Data');
  data.addRow([12, false, 3]);
  data.addRow([5, 6, 7]);
  const bytes = await source.xlsx.writeBuffer();
  const target = new Workbook();
  const prior = target.addWorksheet('Prior');
  prior.getCell('A1').value = 99;
  const load = (options) => target.xlsx.load(bytes, options);
  for (const ignoreNodes of [[], ['sheetData']]) {
    await assert.rejects(load({ ignoreNodes, limits: { maxCells: 5 } }), {
      code: 'LIMIT',
      limit: 'maxCells',
    });
    assert.equal(target.getWorksheet('Prior'), prior);
    assert.equal(prior.getCell('A1').value, 99);
  }
  await load({ limits: { maxCells: 6 } });
  assert.deepEqual(target.getWorksheet('Data').getRow(1).values.slice(1), [12, false, 3]);
});

test('long attributes retain their tag and text limits across block boundaries', () => {
  const long = 'x'.repeat(72000);
  const xml = `<x a='${long}>\t\r\n&#10;' b="${long}"/>`;
  function read(limits, source = xml) {
    const decoder = xmlDecoder(new Budget({ limits }));
    const bytes = Buffer.from(source);
    for (let i = 0; i < bytes.length; i += 4096) decoder.write(bytes.subarray(i, i + 4096));
    return decoder.finish();
  }
  const limits = { maxTagLength: xml.length - 1, maxText: long.length * 2 + 4 };
  const { attrs } = read(limits);
  assert.equal(attrs.a, long + '>  \n');
  assert.equal(attrs.b, long);
  for (const [limit, max] of Object.entries(limits))
    assert.throws(() => read({ [limit]: max - 1 }), { code: 'LIMIT', limit });
  for (const tail of ["' a='0'/>", "&unknown;'/>", "'", "'></y>"])
    assert.throws(() => read({}, `<x a='${long}${tail}`), { code: 'XML' });
});

test('unfinished text, CDATA and comments keep the SAX buffer safeguards', () => {
  for (const prefix of ['<x>', '<x><![CDATA[', '<x><!--', '<x><?pi ']) {
    const decoder = xmlDecoder(new Budget({ limits: { maxText: 12 } }));
    decoder.write(Buffer.from(prefix));
    const block = Buffer.alloc(4096, 65);
    assert.throws(
      () => {
        for (let i = 0; i < 18; i++) decoder.write(block);
      },
      prefix.endsWith('>') || prefix.endsWith('[')
        ? { code: 'LIMIT', limit: 'maxText' }
        : { code: 'XML' },
    );
  }
});

test('frequent budget counters reject bad increments without changing the total', () => {
  for (const limit of ['maxCells', 'maxElements', 'maxText']) {
    const budget = new Budget({ limits: { [limit]: 3 } });
    budget.take(limit, 2);
    for (const amount of [2, -3, 0.5, NaN, Infinity, Number.MAX_SAFE_INTEGER])
      assert.throws(() => budget.take(limit, amount), { code: 'LIMIT', limit });
    budget.take(limit);
    assert.throws(() => budget.take(limit), { code: 'LIMIT', limit });
  }
});
