import test from 'node:test';
import assert from 'node:assert/strict';
import { Readable } from 'node:stream';
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';
import { Workbook, stream } from '@thegu/excelts';
import { metadataFirst } from './reader-fixture.mjs';

const path = 'xl/styles.xml';
async function fixture(format = '0.00000') {
  const book = new Workbook();
  const sheet = book.addWorksheet('Styled');
  const row = sheet.addRow([123.5, 'Label']);
  row.getCell(1).style = { numFmt: format, font: { bold: true } };
  return metadataFirst(await book.xlsx.writeBuffer());
}
function reader(bytes, options = {}) {
  return new stream.xlsx.WorkbookReader(Readable.from([bytes]), {
    entries: 'emit',
    styles: 'cache',
    ...options,
  });
}
function checkXml(view, expected) {
  assert.equal(view.xml, expected);
  assert.equal(view.toXml(), expected);
  assert.equal(view.toXml(null), expected);
  const writes = [];
  view.render({
    writeXml(xml) {
      writes.push(xml);
    },
  });
  view.render(
    {
      writeXml(xml) {
        writes.push(xml);
      },
    },
    null,
  );
  assert.deepEqual(writes, [expected, expected]);
  assert.equal(view.prepare({}), undefined);
  assert.equal(view.reconcile({}), undefined);
  assert.equal(JSON.stringify(view), '{}');
  assert.equal(Object.isFrozen(view), true);
}

test('cached style XML becomes public after the styles entry and remains available on a saved view', async () => {
  const bytes = await fixture();
  const owner = reader(bytes);
  const initial = owner.styles;
  assert.match(initial.xml, /<styleSheet /);
  const stages = [];
  owner.on('entry', (e) => stages.push([e.type, owner.styles === initial]));
  await owner.read();
  assert.deepEqual(stages, [
    ['workbook', true],
    ['styles', true],
    ['shared-strings', false],
    ['worksheet', false],
  ]);
  const first = owner.styles;
  assert.equal(first.getStyleModel(1).numFmt, '0.00000');
  const other = await fixture('0.0000000');
  await owner.read(Readable.from([other]));
  assert.notEqual(owner.styles, first);
  checkXml(first, strFromU8(unzipSync(bytes)[path]));
  checkXml(owner.styles, strFromU8(unzipSync(other)[path]));
  await owner.read(Readable.from([bytes]), { styles: 'ignore' });
  assert.equal(owner.styles, initial);
  assert.ok(!initial.xml.includes('0.00000'));
  checkXml(initial, initial.xml);
});

test('style inspection leaves cached records intact when a sink fails or receives a model', async () => {
  const bytes = await fixture();
  const owner = reader(bytes);
  await owner.read();
  const view = owner.styles;
  const failure = new Error('sink');
  assert.throws(
    () =>
      view.render({
        writeXml() {
          throw failure;
        },
      }),
    (e) => e === failure,
  );
  assert.throws(
    () =>
      view.render(
        {
          writeXml() {
            assert.fail('unsupported model');
          },
        },
        {},
      ),
    TypeError,
  );
  assert.throws(() => view.toXml({}), TypeError);
  assert.equal(view.getStyleModel(1).font.bold, true);
  checkXml(view, strFromU8(unzipSync(bytes)[path]));
});

test('late style XML stays private until its entry while archived rows use preflight styles', async () => {
  const files = unzipSync(await fixture());
  const styles = files[path];
  delete files[path];
  const bytes = zipSync({ ...files, [path]: styles });
  const owner = reader(bytes);
  const initial = owner.styles;
  let number;
  for await (const sheet of owner) {
    assert.equal(owner.styles, initial);
    for await (const row of sheet) number = row.getCell(1).numFmt;
  }
  assert.equal(number, '0.00000');
  checkXml(owner.styles, strFromU8(styles));
});

test('failed style validation cannot expose the invalid part or a previous snapshot', async () => {
  const bytes = await fixture();
  const owner = reader(bytes);
  const initial = owner.styles;
  await owner.read();
  const files = unzipSync(bytes);
  files[path] = strToU8('<invalid/>');
  await assert.rejects(owner.read(Readable.from([zipSync(files)])));
  assert.equal(owner.styles, initial);
  assert.match(initial.xml, /<styleSheet /);
});

test('inspection reuses the validated part without expanding the ZIP twice or bypassing the style limit', async () => {
  const files = unzipSync(await fixture());
  const padded = strFromU8(files[path]).replace(
    '</styleSheet>',
    '<!--' + 'x'.repeat(32000) + '--></styleSheet>',
  );
  files[path] = strToU8(padded);
  const maxExpandedBytes = Object.values(files).reduce((sum, part) => sum + part.length, 0);
  assert.ok(files[path].length > maxExpandedBytes / 2);
  const bytes = zipSync(files);
  const owner = reader(bytes, { limits: { maxExpandedBytes } });
  await owner.read();
  checkXml(owner.styles, padded);
  const small = reader(bytes, { limits: { maxStyles: 1 } });
  const initial = small.styles;
  await assert.rejects(small.read(), { code: 'LIMIT', limit: 'maxStyles' });
  assert.equal(small.styles, initial);
});
