#!/usr/bin/env node
// Compare editable header and footer records with ExcelJS 4.4.0.
// Usage: node test/compare-header-edits.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const refPath = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!refPath) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(refPath, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : await import('@thegu/excelts');
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

const texts = {
  oddHeader: '&Lodd header&C&F',
  oddFooter: '&RPage &P of &N',
  evenHeader: '&Ceven header',
  evenFooter: '&Leven footer',
  firstHeader: '&Cfirst header',
  firstFooter: '&Rfirst footer',
};

function checkHeader(actual, expected, label) {
  for (const key of ['differentFirst', 'differentOddEven', ...Object.keys(texts)]) {
    assert.deepEqual(actual[key], expected[key], `${label}.${key}`);
  }
}

async function write(Lib, streaming) {
  const book = streaming ? new Lib.stream.xlsx.WorkbookWriter() : new Lib.Workbook();
  const optionObject = { oddHeader: 'option header' };
  const options = book.addWorksheet('Options', { headerFooter: optionObject });
  optionObject.oddHeader = 'changed outside';
  assert.equal(options.headerFooter.oddHeader, 'option header', 'creation options are copied');
  const assigned = book.addWorksheet('Assigned');
  const shared = { ...texts, differentFirst: true, differentOddEven: true };
  assigned.headerFooter = shared;
  assert.equal(assigned.headerFooter, shared, 'direct assignment retains identity');
  const sibling = book.addWorksheet('Sibling');
  sibling.headerFooter = shared;
  shared.oddHeader = 'shared live header';
  assert.equal(sibling.headerFooter.oddHeader, 'shared live header', 'shared edits remain live');
  const committed = book.addWorksheet('Committed');
  const postCommit = { oddHeader: 'captured header' };
  committed.headerFooter = postCommit;
  for (const sheet of [options, assigned, sibling, committed]) sheet.addRow([sheet.name]);
  if (streaming) {
    committed.commit();
    postCommit.oddHeader = 'late edit';
    shared.differentFirst = false;
    shared.evenFooter = 'late shared edit';
    await book.commit();
    return book.stream.read();
  }
  return book.xlsx.writeBuffer();
}

for (const Writer of libraries) {
  for (const streaming of [false, true]) {
    const bytes = await write(Writer, streaming);
    for (const Reader of libraries) {
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      const sparse = loaded.getWorksheet('Options').headerFooter;
      checkHeader(sparse, { oddHeader: 'option header' }, 'options round trip');
      for (const name of ['Assigned', 'Sibling']) {
        checkHeader(
          loaded.getWorksheet(name).headerFooter,
          {
            ...texts,
            oddHeader: 'shared live header',
            differentFirst: streaming ? undefined : true,
            differentOddEven: true,
            evenFooter: streaming ? 'late shared edit' : texts.evenFooter,
          },
          name,
        );
      }
      checkHeader(
        loaded.getWorksheet('Committed').headerFooter,
        { oddHeader: 'captured header' },
        'sheet commit isolates later edits',
      );

      sparse.oddFooter = 'added after import';
      sparse.differentOddEven = true;
      sparse.firstFooter = 'second save';
      const second = await loaded.xlsx.writeBuffer();
      for (const Next of libraries) {
        const again = (await new Next.Workbook().xlsx.load(second)).getWorksheet('Options');
        checkHeader(
          again.headerFooter,
          {
            oddHeader: 'option header',
            oddFooter: 'added after import',
            differentOddEven: true,
            firstFooter: 'second save',
          },
          'sparse second save',
        );
      }
    }
  }
}

console.log(
  `Verified header/footer edits across ${libraries.length ** 2 * 2} writer-reader cases and sparse-import second saves`,
);
