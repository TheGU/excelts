#!/usr/bin/env node
// Compare streaming reader style registration against ExcelJS 4.4.0.
// Usage: node test/compare-reader-style-registration.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { Readable } from 'node:stream';
import { metadataFirst } from './reader-fixture.mjs';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const libraries = [ref('exceljs')];
if (!referenceOnly) libraries.push(await import('@thegu/excelts'));
const style = { font: { italic: true }, numFmt: '0.0000000' };

async function archive(Writer, withDxf, custom) {
  const book = new Writer.Workbook();
  const sheet = book.addWorksheet('Styled');
  sheet.getCell('A1').value = 12.34567;
  sheet.getCell('A1').font = { bold: true };
  sheet.getCell('B1').value = 'shared text';
  if (custom) sheet.getCell('A1').numFmt = '0.00000';
  if (withDxf)
    sheet.addConditionalFormatting({
      ref: 'A1',
      rules: [{ type: 'expression', formulae: ['1=1'], style: { font: { bold: true } } }],
    });
  return Buffer.from(await book.xlsx.writeBuffer({ useSharedStrings: true }));
}

function local(view, upstream) {
  const before = view.xml;
  const id = view.addStyleModel(structuredClone(style));
  assert.equal(id, 1);
  assert.notEqual(view.xml, before);
  if (upstream) assert.throws(() => view.getStyleModel(id), TypeError);
  else assert.equal(view.getStyleModel(id).numFmt, style.numFmt);
  append(view, upstream, style, 0, 164);
}

function append(view, upstream, model, index, formatId) {
  const input = structuredClone(model);
  const before = view.xml;
  assert.equal(view.addDxfStyle(input), index);
  const record = view.getDxfStyle(index);
  assert.equal(record.numFmt, model.numFmt);
  assert.equal(record.numFmtId, formatId);
  assert.equal(record.font.italic, true);
  assert.equal(input.numFmtId, upstream ? formatId : undefined);
  assert.equal(input === record, upstream);
  assert.notEqual(view.xml, before);
  assert.equal(view.toXml(), view.xml);
}

let views = 0;
for (const Writer of libraries) {
  for (const withDxf of [false, true])
    for (const custom of [false, true]) {
      const bytes = metadataFirst(await archive(Writer, withDxf, custom));
      for (const library of libraries) {
        const upstream = library === libraries[0];
        const Reader = library.stream.xlsx.WorkbookReader;
        const make = (styles) =>
          new Reader(Readable.from([bytes]), { styles, sharedStrings: 'cache' });
        local(make('cache').styles, upstream);
        const ignored = make('ignore');
        const initial = ignored.styles;
        await ignored.read();
        assert.equal(ignored.styles, initial);
        local(ignored.styles, upstream);

        const cached = make('cache');
        await cached.read();
        const view = cached.styles;
        const bold = view.getStyleModel(1);
        assert.equal(bold.font.bold, true);
        const original = view.xml;
        assert.throws(() => view.addStyleModel(structuredClone(style)), TypeError);
        // ExcelJS can leave a new number format behind on a failed call.
        assert.equal(view.xml !== original, upstream && custom);
        if (withDxf) {
          const first = view.getDxfStyle(0);
          assert.equal(first.font.bold, true);
          append(view, upstream, { font: { italic: true }, numFmt: '0.00' }, 1, 2);
          if (custom) append(view, upstream, style, 2, 165);
          else assert.throws(() => view.addDxfStyle(structuredClone(style)), TypeError);
          assert.equal(view.getDxfStyle(0), first);
        } else {
          assert.throws(() => view.addDxfStyle({ font: { italic: true } }), TypeError);
          assert.throws(() => view.addDxfStyle(structuredClone(style)), TypeError);
        }
        assert.equal(view.getStyleModel(1), bold);
        views += 3;
      }
    }
}
console.log(`Verified registration on ${views} fresh, ignored and cached reader views`);
