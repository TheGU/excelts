#!/usr/bin/env node
// Usage: node test/compare-worksheet-buffer.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';

const prefix = process.argv.find((arg, i) => i > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!process.argv.includes('--reference')) libraries.push(await import('@thegu/excelts'));

function rows(xml) {
  return [...xml.matchAll(/<row\b[^>]*\br="(\d+)"[^>]*>([\s\S]*?)<\/row>/g)].map(
    ([, number, body]) => [
      Number(number),
      [...body.matchAll(/<c\b[^>]*\br="([A-Z]+\d+)"[^>]*>([\s\S]*?)<\/c>/g)].map(
        ([, address, cell]) => [address, cell.replace(/<[^>]+>/g, '')],
      ),
    ],
  );
}

async function check(Source, automatic) {
  const writer = new Source.stream.xlsx.WorkbookWriter();
  const sheet = writer.addWorksheet('Rows');
  const snapshots = [];
  const take = (first = 1) => {
    const value = sheet.stream.toBuffer();
    snapshots.push(value == null ? null : rows(strFromU8(value)).filter(([n]) => n >= first));
    return value;
  };

  const initial = take();
  assert.equal(sheet.stream.bufSize, 65536);
  assert.equal(sheet.stream.batch, true);
  assert.match(initial.toString(), /<worksheet .*<sheetFormatPr /s);
  assert.doesNotMatch(initial.toString(), /<sheetData>/);
  sheet.addRow(['ordinary']).commit();
  assert.ok(take()?.length > initial.length);

  for (let i = 0; i < 4000; i++) sheet.addRow([i, 'sample']).commit();
  // Different XML encodings shift the beginning of the active block.
  const rolled = sheet.stream.toBuffer();
  assert.ok(rolled.length > 0 && rolled.length <= sheet.stream.bufSize);
  assert.ok(!rolled.includes('ordinary'));
  assert.match(rolled.toString(), /<\/row>$/);
  sheet.stream.cork();
  for (let i = 4000; i < 5500; i++) sheet.addRow([i, 'sample']).commit();
  sheet.addRow(['corked']).commit();
  const corked = take(4002);
  assert.deepEqual(corked.subarray(0, rolled.length), rolled);
  assert.equal(snapshots.at(-1).length, 1501);
  assert.ok(corked && corked.length > 64 * 1024);
  sheet.stream.uncork();
  assert.equal(take(), null);

  const fragment = Buffer.from('<row r="5503"><c r="A5503"><v>42</v></c></row>');
  await sheet.stream.write(fragment.subarray(0, 19));
  const partial = take();
  assert.ok(partial?.includes(fragment.subarray(0, 19)));
  await sheet.stream.write(fragment.subarray(19));
  const complete = take();
  assert.ok(complete?.includes(fragment));
  assert.ok(partial && complete && complete.length > partial.length);

  await sheet.stream.write(' '.repeat(sheet.stream.bufSize - fragment.length));
  assert.equal(sheet.stream.toBuffer().length, sheet.stream.bufSize);
  await sheet.stream.write('\n');
  assert.deepEqual(sheet.stream.toBuffer(), Buffer.from('\n'));

  if (automatic) {
    await writer.commit();
  } else {
    sheet.commit();
    assert.equal(take(), null);
    await writer.commit();
  }

  assert.equal(sheet.stream.toBuffer(), null);
  const archive = writer.stream.read();
  assert.ok(archive);
  const xml = strFromU8(unzipSync(archive)['xl/worksheets/sheet1.xml']);
  const finalRows = rows(xml);
  assert.ok(finalRows.some(([n]) => n === 1));
  assert.ok(finalRows.some(([n]) => n === 5503));
  assert.ok(finalRows.some(([n]) => n === 5502));
  for (const Reader of libraries) {
    const loaded = await new Reader.Workbook().xlsx.load(archive);
    const loadedSheet = loaded.getWorksheet('Rows');
    assert.equal(loadedSheet.getCell('A1').value, 'ordinary');
    assert.equal(loadedSheet.getCell('A5503').value, 42);
    for (let i = 0; i < 5500; i++) {
      assert.equal(loadedSheet.getCell(`A${i + 2}`).value, i);
      assert.equal(loadedSheet.getCell(`B${i + 2}`).value, 'sample');
    }
    assert.equal(loadedSheet.getCell('A5502').value, 'corked');
  }
  return snapshots;
}

const expected = await check(ExcelJS, false);
const expectedAutomatic = await check(ExcelJS, true);
if (libraries.length > 1) {
  assert.deepEqual(await check(libraries[1], false), expected);
  assert.deepEqual(await check(libraries[1], true), expectedAutomatic);
}

console.log(`Checked worksheet stream snapshots across ${libraries.length} writer(s)`);
