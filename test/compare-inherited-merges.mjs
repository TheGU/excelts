// Compare inherited axis styles on blank merge followers with ExcelJS 4.4.0.
// Usage: node test/compare-inherited-merges.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

const cases = [];
for (const axis of ['row font', 'column number format', 'both'])
  for (const allocated of [false, true])
    for (const method of ['mergeCells', 'mergeCellsWithoutStyle'])
      cases.push({ axis, allocated, method });

function value(sheet, address, axis) {
  const cell = sheet.getCell(address);
  const result = { value: cell.value ?? null };
  if (axis === 'row font' || axis === 'both') result.font = cell.font ?? null;
  if (axis === 'column number format' || axis === 'both') result.numFmt = cell.numFmt ?? null;
  return result;
}
function configure(sheet, axis) {
  if (axis === 'row font' || axis === 'both')
    sheet.getRow(1).font = { bold: true, color: { argb: 'FF123456' } };
  if (axis === 'column number format' || axis === 'both') sheet.getColumn(2).numFmt = '0.000';
}
function observe(sheet, axis, merged) {
  const master = sheet.getCell('A1');
  const follower = sheet.getCell('B1');
  assert.equal(master.value, 'written through follower');
  assert.equal(follower.master, merged ? master : follower);
  assert.equal(follower.value, merged ? master.value : null);
  if (!merged) {
    if (axis !== 'column number format') assert.equal(follower.font?.bold, true);
    if (axis !== 'row font') assert.equal(follower.numFmt, '0.000');
  }
  return { master: value(sheet, 'A1', axis), follower: value(sheet, 'B1', axis) };
}
async function output(lib, samples, streaming) {
  const book = streaming
    ? new lib.stream.xlsx.WorkbookWriter({ useStyles: true })
    : new lib.Workbook();
  const before = samples.map(({ axis, allocated, method }, i) => {
    const sheet = book.addWorksheet('Case' + i);
    configure(sheet, axis);
    const held = allocated ? sheet.getCell('B1') : undefined;
    sheet[method]('A1:B1');
    const follower = sheet.getCell('B1');
    if (held) assert.equal(follower, held);
    assert.equal(follower.style === sheet.getCell('A1').style, method === 'mergeCells');
    follower.value = 'written through follower';
    return observe(sheet, axis, true);
  });
  if (streaming) {
    await book.commit();
    return { before, bytes: book.stream.read() };
  }
  const bytes = await book.xlsx.writeBuffer();
  const after = read(book, samples, true);
  return { before, bytes, after };
}
function read(book, samples, unmerge) {
  return samples.map(({ axis }, i) => {
    const sheet = book.getWorksheet('Case' + i);
    const before = observe(sheet, axis, unmerge);
    if (!unmerge) return before;
    sheet.unMergeCells('B1');
    return { before, after: observe(sheet, axis, false) };
  });
}

let transfers = 0,
  secondReads = 0;
for (const streaming of [false, true]) {
  // ExcelJS streaming sheets have no mergeCellsWithoutStyle method.
  const samples = cases.filter((c) => !streaming || c.method === 'mergeCells');
  const references = new Map();
  for (const Writer of libraries) {
    const { before, after, bytes } = await output(Writer, samples, streaming);
    for (const Reader of libraries) {
      const copy = await new Reader.Workbook().xlsx.load(bytes);
      const loaded = read(copy, samples, true);
      transfers++;
      const second = await copy.xlsx.writeBuffer();
      const reloaded = [];
      for (const SecondReader of libraries) {
        reloaded.push(read(await new SecondReader.Workbook().xlsx.load(second), samples, false));
        secondReads++;
      }
      const record = { before, after, loaded, reloaded };
      if (Writer === ExcelJS) references.set(Reader, record);
      else assert.deepEqual(record, references.get(Reader), streaming ? 'streaming' : 'document');
    }
  }
}
console.log(
  `Matched ${cases.length} inherited-style cases across ${transfers} transfers and ${secondReads} second reads`,
);
