import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { PassThrough } from 'node:stream';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
// The stream package that archivers and upload clients bring along.
const { PassThrough: ForeignPassThrough, Writable: ForeignWritable } = ref('readable-stream');
const libraries = [ExcelJS];
if (!referenceOnly) libraries.push(await import('@thegu/excelts'));

const directory = await mkdtemp(join(tmpdir(), 'excelts-writer-destinations-'));
async function verify(Writer) {
  const filename = join(directory, 'selected.xlsx');
  const sentinel = join(directory, 'unused.xlsx');
  await writeFile(sentinel, 'unchanged');
  for (const mode of ['stream', 'both', 'lazy', 'file', 'memory', 'empty', 'foreign']) {
    const chunks = [];
    const stream = mode === 'foreign' ? new ForeignPassThrough() : new PassThrough();
    stream.on('data', (chunk) => chunks.push(Buffer.from(chunk)));
    const options = {
      stream: { stream },
      both: { stream, filename: sentinel },
      lazy: {
        stream,
        get filename() {
          throw new Error('unused path');
        },
      },
      file: { filename },
      memory: {},
      empty: { filename: '' },
      foreign: { stream },
    }[mode];
    const book = new Writer.stream.xlsx.WorkbookWriter(options);
    if (options.stream) assert.equal(book.stream, stream, mode);
    book.addWorksheet('Original').addRow([17]).commit();
    await book.commit();
    assert.equal(await readFile(sentinel, 'utf8'), 'unchanged', mode);
    const output = options.stream
      ? Buffer.concat(chunks)
      : mode === 'file'
        ? await readFile(filename)
        : book.stream.read();
    assert.ok(Buffer.isBuffer(output), mode);
    for (const Reader of libraries) {
      const copy = await new Reader.Workbook().xlsx.load(output);
      assert.equal(copy.getWorksheet('Original').getCell('A1').value, 17, mode);
    }
    if (mode === 'file') await rm(filename);
  }
}
// ExcelJS cannot stop a write, and waits forever for a stream that is closed.
async function verifyStops({ stream: { xlsx } }) {
  let writing;
  const started = new Promise((resolve) => (writing = resolve));
  const sink = new ForeignWritable({
    write: (_chunk, _encoding, done) => writing(done),
  });
  const book = new xlsx.WorkbookWriter({ stream: sink });
  book.addWorksheet('Original').addRow([17]).commit();
  const committing = book.commit();
  const done = await started;
  book.abort(new Error('stopped'));
  await assert.rejects(committing, /stopped/);
  assert.equal(sink.destroyed, true);
  // Fails the process unless the writer still observes its destination.
  done(new Error('disk full'));
  await new Promise((resolve) => setImmediate(resolve));
  const late = new xlsx.WorkbookWriter({ stream: sink });
  late.addWorksheet('Original');
  await assert.rejects(late.commit(), /closed before finish/);
}
try {
  for (const Writer of libraries) await verify(Writer);
  if (!referenceOnly) await verifyStops(libraries[1]);
  console.log(
    `Verified seven writer destinations in ${7 * libraries.length ** 2} workbook transfers`,
  );
} finally {
  await rm(directory, { recursive: true, force: true });
}
