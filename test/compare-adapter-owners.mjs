// Compare document adapter ownership and model transfers with ExcelJS 4.4.0.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { Readable } from 'node:stream';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [['ExcelJS', ExcelJS]];
if (!referenceOnly) libraries.push(['ExcelTS', (await import('@thegu/excelts')).default]);

async function observe(lib) {
  const book = new lib.Workbook();
  const xlsx = book.xlsx;
  const csv = book.csv;
  book.addWorksheet('Initial').addRow(['stable']);
  assert.equal(xlsx.workbook, book);
  assert.equal(csv.workbook, book);
  assert.equal(csv.worksheet, null);

  const source = new lib.Workbook();
  source.addWorksheet('Data').addRow(['value', 42]);
  const bytes = await source.xlsx.writeBuffer();
  const target = new lib.Workbook();
  const targetXlsx = target.xlsx;
  assert.equal(await targetXlsx.load(bytes), target);
  assert.equal(targetXlsx.workbook, target);
  assert.equal(target.xlsx, targetXlsx);
  assert.equal(target.getWorksheet('Data').getCell('B1').value, 42);
  const loadedValue = target.getWorksheet('Data').getCell('B1').value;
  await assert.rejects(targetXlsx.load(Uint8Array.of(1)));
  assert.equal(
    target.getWorksheet('Data').getCell('B1').value,
    loadedValue,
    'failed load keeps prior content',
  );
  assert.equal(target.xlsx, targetXlsx);

  const csvTarget = new lib.Workbook();
  const reader = csvTarget.csv;
  const parsed = await reader.read(Readable.from(['value,42']));
  assert.equal(parsed.getCell('B1').value, 42);
  assert.equal(csvTarget.csv, reader);
  assert.equal(reader.workbook, csvTarget);
  assert.equal(reader.worksheet, null);

  const container = new lib.ModelContainer();
  container.model = source.model;
  const containerXlsx = container.xlsx;
  assert.equal(containerXlsx.workbook, container);
  const transferred = await containerXlsx.writeBuffer();
  const received = await new lib.Workbook().xlsx.load(transferred);
  assert.equal(received.getWorksheet('Data').getCell('B1').value, 42);
  const receiver = new lib.ModelContainer();
  const prior = receiver.model;
  assert.equal(await receiver.xlsx.load(transferred), receiver);
  assert.equal(receiver.xlsx.workbook, receiver);
  assert.equal(receiver.model.worksheets[0].rows[0].cells[1].value, 42);
  const transferredModel = receiver.model;
  await assert.rejects(receiver.xlsx.load(Uint8Array.of(1)));
  assert.equal(receiver.model, transferredModel, 'failed container load keeps its prior model');
  assert.notEqual(receiver.model, prior);

  await xlsx.writeBuffer();
  await csv.writeBuffer();
  assert.equal(book.xlsx, xlsx);
  assert.equal(book.csv, csv);
  assert.equal(xlsx.workbook, book);
  assert.equal(csv.workbook, book);
  assert.equal(container.xlsx, containerXlsx);
  assert.equal(containerXlsx.workbook, container);
  return 'owners, stable writes, CSV read, XLSX load failures and ModelContainer transfers';
}

for (const [name, lib] of libraries) {
  const evidence = await observe(lib);
  console.log(`${name}: verified ${evidence}`);
}
