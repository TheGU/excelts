// Classify isolated writer style transform methods against ExcelJS 4.4.0.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { Readable } from 'node:stream';
import { strFromU8, unzipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const parseSax = ref('exceljs/lib/utils/parse-sax');
const readers = [ExcelJS];
if (!referenceOnly) readers.push(await import('@thegu/excelts'));

// A parser can replace the serializer's state. Keep each probe independent
// and verify the saved bytes before touching that state.
async function run(useStyles, method) {
  const book = new ExcelJS.stream.xlsx.WorkbookWriter({ useStyles });
  const sheet = book.addWorksheet('Probe');
  sheet.addRow([3.25, new Date('2024-01-02T03:04:05.000Z')]).commit();
  sheet.commit();
  await book.commit();
  const saved = book.stream.read();
  const styles = book.styles;
  const before = styles.xml;
  const xml = strFromU8(unzipSync(saved)['xl/styles.xml']);
  assert.equal(before, xml);
  for (const Reader of readers) {
    const copy = await new Reader.Workbook().xlsx.load(saved);
    assert.equal(copy.getWorksheet('Probe').getCell('A1').value, 3.25);
    assert.equal(
      copy.getWorksheet('Probe').getCell('B1').value.toISOString(),
      '2024-01-02T03:04:05.000Z',
    );
  }
  assert.match(before, /<cellXfs count="2">/);
  const input = () => Readable.from([Buffer.from(xml)]);
  let drains = 0;
  const ops = {
    init: () => styles.init(),
    initIndex: () => styles.initIndex(),
    reset: () => styles.reset(),
    mergeModel: () => styles.mergeModel({ probe: true }),
    parseOpen: () => styles.parseOpen({ name: 'styleSheet', attributes: {} }),
    parseText: () => styles.parseText(' '),
    parseClose: () => styles.parseClose('styleSheet'),
    parse: () => styles.parse(parseSax(input())),
    parseStream: () =>
      styles.parseStream(
        useStyles
          ? input()
          : {
              autodrain() {
                drains++;
              },
            },
      ),
  };
  const label = `${method} with useStyles=${useStyles}`;
  const result = await ops[method]();
  assert.equal(drains, Number(method === 'parseStream' && !useStyles), label);
  if (method === 'parse' || (method === 'parseStream' && useStyles)) {
    assert.equal(result, styles.model, label);
    assert.equal(result.styles.length, 2, label);
    assert.match(styles.xml, /\[object Object\]/, label);
    return;
  }
  const expected = method === 'parseOpen' ? true : method === 'parseClose' ? false : undefined;
  assert.equal(result, expected, label);
  if (method === 'mergeModel') assert.equal(styles.model.probe, true, label);
  if (method === 'reset' || method === 'parseClose')
    assert.throws(() => styles.xml, TypeError, label);
  else if (method === 'init') assert.match(styles.xml, /<cellXfs count="1">/, label);
  else if (!useStyles && (method === 'parseOpen' || method === 'initIndex'))
    assert.match(styles.xml, /\[object Object\]/, label);
  else assert.equal(styles.xml, before, label);
}

const methods = [
  'init',
  'initIndex',
  'reset',
  'mergeModel',
  'parseOpen',
  'parseText',
  'parseClose',
  'parse',
  'parseStream',
];
for (const useStyles of [false, true]) for (const method of methods) await run(useStyles, method);
console.log(
  `Checked ${methods.length} ExcelJS style transforms in both modes and ${2 * methods.length * readers.length} workbook reads`,
);
