#!/usr/bin/env node
// Paired XLSX workflow checks for the ExcelJS 4.4.0 README examples.
// Usage: node test/compare-xlsx-examples.mjs /tmp/excelts-reference
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { Readable, Writable } from 'node:stream';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { finished } from 'node:stream/promises';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';

const refPath = process.argv[2];
if (!refPath) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(resolve(refPath, 'package.json'));
const ExcelJS = requireRef('exceljs');
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');

const date = new Date('2024-03-05T12:30:00.000Z');
function fixture(lib) {
  const workbook = new lib.Workbook();
  workbook.creator = 'XLSX example probe';
  const first = workbook.addWorksheet('Records');
  first.getCell('A1').value = 'sample';
  first.getCell('B1').value = 17.25;
  first.getCell('C1').value = date;
  first.getCell('C1').numFmt = 'yyyy-mm-dd';
  first.getCell('D1').value = { formula: 'B1*2', result: 34.5 };
  first.getCell('A2').dataValidation = {
    type: 'list',
    allowBlank: true,
    formulae: ['"one,two"'],
  };
  first.mergeCells('E1:F1');
  first.getCell('E1').value = 'merged';
  workbook.addWorksheet('Notes').getCell('A1').value = 'second sheet';
  return workbook;
}

function checkWorkbook(workbook, ignoredValidations) {
  assert.equal(workbook.creator, 'XLSX example probe');
  assert.deepEqual(
    workbook.worksheets.map((sheet) => sheet.name),
    ['Records', 'Notes'],
  );
  const sheet = workbook.getWorksheet('Records');
  assert.equal(sheet.getCell('A1').value, 'sample');
  assert.equal(sheet.getCell('B1').value, 17.25);
  assert.equal(sheet.getCell('C1').value.toISOString(), date.toISOString());
  assert.equal(sheet.getCell('C1').numFmt, 'yyyy-mm-dd');
  assert.deepEqual(sheet.getCell('D1').value, { formula: 'B1*2', result: 34.5 });
  assert.equal(sheet.getCell('E1').value, 'merged');
  assert.equal(sheet.getCell('F1').value, 'merged');
  assert.equal(sheet.getCell('F1').master.address, 'E1');
  assert.equal(workbook.getWorksheet('Notes').getCell('A1').value, 'second sheet');
  if (ignoredValidations) assert.equal(sheet.getCell('A2').dataValidation, undefined);
  else
    assert.deepEqual(sheet.getCell('A2').dataValidation, {
      type: 'list',
      allowBlank: true,
      formulae: ['"one,two"'],
    });
}

async function bytesFor(lib, method, dir) {
  const workbook = fixture(lib);
  if (method === 'writeBuffer') return Buffer.from(await workbook.xlsx.writeBuffer());
  if (method === 'write') {
    const chunks = [];
    const stream = new Writable({
      write(chunk, _encoding, callback) {
        chunks.push(Buffer.from(chunk));
        callback();
      },
    });
    await workbook.xlsx.write(stream);
    await finished(stream, { cleanup: true });
    assert.equal(stream.writableFinished, true, 'writer stream completed');
    return Buffer.concat(chunks);
  }
  const path = join(dir, 'written.xlsx');
  await workbook.xlsx.writeFile(path);
  return readFile(path);
}

function* split(data) {
  for (let offset = 0; offset < data.length; offset += 113)
    yield data.subarray(offset, offset + 113);
}

async function read(lib, method, data, dir) {
  const workbook = new lib.Workbook();
  let returned;
  if (method === 'stream') returned = await workbook.xlsx.read(Readable.from(split(data)));
  else if (method === 'readFile') {
    const path = join(dir, 'input.xlsx');
    await writeFile(path, data);
    returned = await workbook.xlsx.readFile(path);
  } else if (method === 'selective') {
    returned = await workbook.xlsx.load(data, { ignoreNodes: ['dataValidations'] });
  } else returned = await workbook.xlsx.load(data);
  assert.equal(returned, workbook, method + ' returns the populated workbook');
  checkWorkbook(workbook, method === 'selective');
}

const libraries = { ExcelJS, ExcelTS: await import('@thegu/excelts') };
const dir = await mkdtemp(join(tmpdir(), 'excelts-xlsx-examples-'));
const paths = new Set();
try {
  for (const [source, writer] of Object.entries(libraries)) {
    for (const output of ['writeBuffer', 'write', 'writeFile']) {
      const data = await bytesFor(writer, output, dir);
      for (const [target, reader] of Object.entries(libraries)) {
        for (const input of ['load', 'stream', 'readFile', 'selective']) {
          const path = [source, output, target, input].join(' / ');
          try {
            await read(reader, input, data, dir);
            paths.add(path);
          } catch (cause) {
            throw new Error(path, { cause });
          }
        }
      }
    }
  }
} finally {
  await rm(dir, { recursive: true, force: true });
}
assert.equal(paths.size, 48);
console.log(`Passed ${paths.size} XLSX document paths with both libraries as writers and readers`);
