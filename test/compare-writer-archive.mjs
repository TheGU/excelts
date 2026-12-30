// Compare the streaming writer's public archive stream with ExcelJS 4.4.0.
import assert from 'node:assert/strict';
import { PassThrough } from 'node:stream';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { unzipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!referenceOnly) libraries.push(await import('@thegu/excelts'));

async function verify(Writer, Readers, zip) {
  const writer = new Writer.stream.xlsx.WorkbookWriter({ zip, useStyles: true });
  assert.equal(writer.zip.pointer(), 0);
  const chunks = [];
  const pipedChunks = [];
  const sink = new PassThrough();
  writer.zip.on('data', (chunk) => chunks.push(Buffer.from(chunk)));
  writer.zip.pipe(sink);
  sink.on('data', (chunk) => pipedChunks.push(Buffer.from(chunk)));
  const entries = [];
  const progress = [];
  const lifecycle = [];
  writer.zip.on('entry', ({ name, sourceType, store, type }) => {
    assert.equal(type, 'file');
    assert.equal(store, !!zip?.store);
    assert.equal(sourceType, name === 'xl/worksheets/sheet1.xml' ? 'stream' : 'buffer');
    entries.push(name);
  });
  writer.zip.on('progress', ({ entries: count }) => progress.push(count.processed));
  writer.zip.on('finish', () => lifecycle.push('finish'));
  writer.zip.on('end', () => lifecycle.push('end'));

  const sheet = writer.addWorksheet('Archive');
  sheet.addRow(['alpha', 1]).commit();
  sheet.addRow(['beta', 2]).commit();
  await writer.commit();
  const bytes = Buffer.concat(chunks);
  const piped = Buffer.concat(pipedChunks);
  assert.ok(bytes.length > 0);
  assert.equal(writer.zip.pointer(), bytes.length);
  assert.deepEqual(piped, bytes);
  assert.deepEqual(writer.stream.read(), bytes);
  assert.equal(sink.writableFinished, true);
  const parts = unzipSync(bytes);
  assert.deepEqual(entries.slice().sort(), Object.keys(parts).sort());
  assert.deepEqual(
    progress,
    entries.map((_, i) => i + 1),
  );
  assert.deepEqual(lifecycle, ['finish', 'end']);
  for (const Reader of Readers) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    const sheet = copy.getWorksheet('Archive');
    assert.deepEqual(
      [sheet.getRow(1).values.slice(1), sheet.getRow(2).values.slice(1)],
      [
        ['alpha', 1],
        ['beta', 2],
      ],
    );
  }
}

async function verifyMedia(Writer) {
  const writer = new Writer.stream.xlsx.WorkbookWriter();
  writer.addImage({ extension: 'png', buffer: Buffer.from([137, 80, 78, 71]) });
  writer.addImage({ extension: 'png', buffer: Buffer.from([1, 2, 3]) });
  const refs = await writer.addMedia();
  assert.equal(refs.length, 2);
  assert.ok(refs.every((reference) => reference === writer.zip));
  writer.zip.abort();
}

for (const zip of [undefined, { forceZip64: true }, { store: true }]) {
  for (const Writer of libraries) await verify(Writer, libraries, zip);
}
for (const Writer of libraries) await verifyMedia(Writer);
console.log(
  `Verified archive lifecycle, media references and ${libraries.length ** 2 * 3} writer-reader transfers`,
);
