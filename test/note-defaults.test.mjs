import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook, stream } from '@thegu/excelts';
import { unzipSync, strFromU8, strToU8, zipSync } from 'fflate';

const standard = [0.13, 0.13, 0.25, 0.25];
const changed = [0.21, 0.32, 0.43, 0.54];
const text = 'Review';
const single = { texts: [{ text }] };
const drawing = 'xl/drawings/vmlDrawing1.vml';

for (const streaming of [true, false]) {
  test(
    'automatic note insets survive ' +
      (streaming ? 'streaming' : 'document') +
      ' output and a second save',
    async () => {
      const book = streaming ? new stream.xlsx.WorkbookWriter() : new Workbook();
      const sheet = book.addWorksheet('Notes');
      const examples = [standard, changed, ...standard.map((_, i) => standard.with(i, 0))];
      for (const [i, inset] of examples.entries()) {
        const cell = sheet.getCell(i + 1, 1);
        cell.value = 17;
        cell.note = { ...single, margins: { inset } };
      }
      if (streaming) await book.commit();
      let bytes = streaming ? book.stream.read() : await book.xlsx.writeBuffer();
      for (let pass = 0; pass < 2; pass++) {
        const vml = strFromU8(unzipSync(bytes)[drawing]);
        assert.match(vml, /inset="2.1mm,3.2mm,4.3mm,5.4mm"/);
        const copy = await new Workbook().xlsx.load(bytes);
        for (const [i, inset] of examples.entries()) {
          const note = copy.getWorksheet().getCell(i + 1, 1).note;
          if (!i) assert.equal(note, text);
          else
            assert.deepEqual(note, {
              ...single,
              margins: { insetmode: 'auto', inset },
              protection: { locked: 'True', lockText: 'True' },
              editAs: 'absolute',
            });
        }
        bytes = await copy.xlsx.writeBuffer();
      }
    },
  );
}

test('single-run defaults depend on converted dimensions and invalid margins are ignored', async () => {
  const book = new Workbook();
  const cell = book.addWorksheet().getCell('A1');
  cell.value = 42;
  cell.note = text;
  const files = unzipSync(await book.xlsx.writeBuffer());
  const source = strFromU8(files[drawing]);
  const patch = (inset) => {
    const changed = source.replace('inset="1.3mm,1.3mm,2.5mm,2.5mm"', 'inset="' + inset + '"');
    assert.notEqual(changed, source);
    return zipSync({ ...files, [drawing]: strToU8(changed) });
  };
  const defaults = await new Workbook().xlsx.load(patch('0.13cm,0.13cm,0.25cm,0.25cm'));
  assert.equal(defaults.getWorksheet().getCell('A1').note, text);
  const custom = await new Workbook().xlsx.load(patch('0.13cm,0.13cm,0.25cm,0.1in'));
  assert.deepEqual(
    custom.getWorksheet().getCell('A1').note.margins.inset,
    [0.13, 0.13, 0.25, 0.254],
  );
  for (const bad of [
    '1.3mm',
    '1.3mm,1.3mm,2.5mm',
    '1.3mm,1.3mm,2.5mm,2.5mm,2.5mm',
    '1mm,2mm,3mm,99999cm',
  ]) {
    const { note, value } = (await new Workbook().xlsx.load(patch(bad)))
      .getWorksheet()
      .getCell('A1');
    assert.equal(note, text, bad);
    assert.equal(value, 42);
  }
});

test('independent protection fields preserve defaults on one plain run', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Flags');
  for (const [i, protection] of [{}, { locked: 'False' }, { lockText: 'False' }].entries()) {
    const cell = sheet.getCell(i + 1, 1);
    cell.value = 17;
    cell.note = { ...single, protection };
  }
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const loaded = copy.getWorksheet();
  assert.equal(loaded.getCell('A1').note, text);
  assert.deepEqual(loaded.getCell('A2').note.protection, { locked: 'False', lockText: 'True' });
  assert.deepEqual(loaded.getCell('A3').note.protection, { locked: 'True', lockText: 'False' });
});
