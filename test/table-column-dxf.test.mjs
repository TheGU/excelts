import assert from 'node:assert/strict';
import test from 'node:test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { Workbook, stream } from '@thegu/excelts';

const part = 'xl/tables/table1.xml';
const styles = 'xl/styles.xml';
const format = () => ({ font: { bold: true, color: { argb: 'FF113355' } }, numFmt: '0.00' });
function create(book = new Workbook()) {
  const sheet = book.addWorksheet('Grid');
  const table = sheet.addTable({
    name: 'Sales',
    ref: 'B2',
    columns: [{ name: 'Name' }, { name: 'Qty', style: format() }],
    rows: [['A', 4]],
  });
  return { book, sheet, table };
}
const load = async (bytes) => (await new Workbook().xlsx.load(bytes)).getWorksheet('Grid');

test('table styles share differential ids with conditional rules and survive committed edits', async () => {
  const { book, sheet, table } = create();
  table.addColumn({ name: 'More', style: format() }, [7], 2);
  table.commit();
  sheet.addConditionalFormatting({
    ref: 'C3',
    rules: [{ type: 'expression', formulae: ['C3>1'], style: format() }],
  });
  const bytes = await book.xlsx.writeBuffer(),
    files = unzipSync(bytes);
  const xml = strFromU8(files[part]);
  assert.equal(xml.match(/dataDxfId="0"/g)?.length, 2);
  assert.doesNotMatch(xml, / dxfId=/);
  assert.match(strFromU8(files[styles]), /<dxfs count="1">/);
  assert.match(strFromU8(files['xl/worksheets/sheet1.xml']), /dxfId="0"/);
  const copy = await load(bytes),
    copied = copy.getTable('Sales');
  const field = copied.getColumn(1);
  assert.deepEqual(field.style, format());
  field.style.font.color.argb = 'FF556677';
  assert.equal(copied.getColumn(2).style.font.color.argb, 'FF113355');
  assert.equal(copy.conditionalFormattings[0].rules[0].style.font.color.argb, 'FF113355');
  copied.addRow(['B', 9, 10]);
  copied.commit();
  assert.equal(copy.getCell('C4').font.color.argb, 'FF556677');
  assert.equal(copy.getCell('C4').numFmt, '0.00');
  const model = new Workbook();
  model.model = copy.workbook.model;
  assert.deepEqual(model.getWorksheet().getTable('Sales').getColumn(1).style, field.style);
  const again = await load(await copy.workbook.xlsx.writeBuffer());
  assert.deepEqual(again.getTable('Sales').getColumn(1).style, field.style);
  assert.equal(again.getCell('D4').font.color.argb, 'FF113355');
});

async function inputWith(attribute) {
  const { book, sheet } = create();
  sheet.addConditionalFormatting({
    ref: 'C3',
    rules: [{ type: 'expression', formulae: ['C3>0'], style: { font: { italic: true } } }],
  });
  const files = unzipSync(await book.xlsx.writeBuffer());
  const ruleId = strFromU8(files['xl/worksheets/sheet1.xml']).match(/dxfId="(\d+)"/)[1];
  files[part] = strToU8(
    strFromU8(files[part])
      .replace(/ dataDxfId="\d+"/g, '')
      .replace('name="Qty"', 'name="Qty" ' + attribute.replaceAll('INDEX', ruleId)),
  );
  return zipSync(files);
}

for (const attr of ['dxfId', 'dataDxfId']) {
  test(
    'import ' + attr + ' without applying it to existing cells or clearing unrelated styles',
    async () => {
      const sheet = await load(await inputWith(attr + '="INDEX"'));
      const table = sheet.getTable('Sales');
      assert.deepEqual(table.getColumn(1).style, { font: { italic: true } });
      assert.equal(sheet.getCell('C3').font.bold, true);
      assert.equal(sheet.getCell('C3').font.italic, undefined);
      table.commit();
      assert.equal(sheet.getCell('C3').font.bold, true);
      sheet.getCell('C4').alignment = { horizontal: 'right' };
      table.addRow(['B', 5]);
      table.commit();
      assert.equal(sheet.getCell('C4').font.italic, true);
      assert.equal(sheet.getCell('C4').alignment.horizontal, 'right');
      const files = unzipSync(await sheet.workbook.xlsx.writeBuffer());
      assert.match(strFromU8(files[part]), /dataDxfId="0"/);
      assert.doesNotMatch(strFromU8(files[part]), / dxfId=/);
    },
  );
}

test('unknown table style references are ignored', async () => {
  for (const attr of [
    'dxfId="-1"',
    'dataDxfId="1.5"',
    'dataDxfId="88888"',
    'dxfId="INDEX" dataDxfId="99"',
  ]) {
    const sheet = await load(await inputWith(attr));
    assert.equal(sheet.getTable('Sales').getColumn(1).style?.font, undefined, attr);
    assert.equal(sheet.getCell('C3').font.bold, true);
  }
});

test('nested edits reach the committed style even while a column insertion is pending', async () => {
  const { book, table } = create();
  table.getColumn(1).style.font.italic = true;
  table.addColumn({ name: 'New', style: { font: { strike: true } } }, [9], 1);
  const pending = (await load(await book.xlsx.writeBuffer())).getTable('Sales');
  assert.equal(pending.getColumn(1).name, 'Qty');
  assert.equal(pending.getColumn(1).style.font.italic, true);
  table.commit();
  const saved = (await load(await book.xlsx.writeBuffer())).getTable('Sales');
  assert.equal(saved.getColumn(1).style.font.strike, true);
  assert.equal(saved.getColumn(2).style.font.italic, true);
  table.removeColumns(1, 2);
  table.commit();
  const files = unzipSync(await book.xlsx.writeBuffer());
  assert.doesNotMatch(strFromU8(files[part]), /DxfId/);
  assert.match(strFromU8(files[styles]), /<dxfs count="0">/);
});

for (const useStyles of [false, true]) {
  test('streaming and buffered table output respect useStyles=' + useStyles, async () => {
    const { book } = create();
    const writer = new stream.xlsx.WorkbookWriter({ useStyles });
    create(writer);
    await writer.commit();
    for (const bytes of [writer.stream.read(), await book.xlsx.writeBuffer({ useStyles })]) {
      assert.equal(strFromU8(unzipSync(bytes)[part]).includes('dataDxfId'), useStyles);
      const copy = await load(bytes);
      assert.equal(
        copy.getTable('Sales').getColumn(1).style?.font?.bold,
        useStyles ? true : undefined,
      );
    }
  });
}

test('a second style id and equivalent column references resolve numerically', async () => {
  const { book, table } = create();
  table.addColumn({ name: 'Cost', style: { numFmt: '0.0000' } }, [5], 2);
  table.commit();
  const files = unzipSync(await book.xlsx.writeBuffer());
  const xml = strFromU8(files[part]);
  assert.match(xml, /name="Cost"[^>]*dataDxfId="1"/);
  files[part] = strToU8(xml.replace('dataDxfId="1"', 'dataDxfId="1" dxfId="01"'));
  const copy = await load(zipSync(files));
  assert.equal(copy.getTable('Sales').getColumn(2).style.numFmt, '0.0000');
});

test('the style budget includes each detached column format and its gradient stops', async () => {
  const { book, table } = create();
  const style = {
    fill: {
      type: 'gradient',
      gradient: 'angle',
      degree: 30,
      stops: [
        { position: 0, color: { argb: 'FF112233' } },
        { position: 1, color: { argb: 'FF334455' } },
      ],
    },
  };
  table.getColumn(0).style = style;
  table.getColumn(1).style = style;
  table.commit();
  const bytes = await book.xlsx.writeBuffer();
  const xml = strFromU8(unzipSync(bytes)[styles]);
  assert.match(xml, /<dxfs count="1">/);
  // The differential format counts too, and so do the format and the name of Normal.
  const records = Number(xml.match(/<cellXfs count="(\d+)"/)[1]) + 3;
  const limited = (maxStyles) => new Workbook().xlsx.load(bytes, { limits: { maxStyles } });
  await assert.rejects(limited(records + 5), { code: 'LIMIT', limit: 'maxStyles' });
  const copy = await limited(records + 6);
  const imported = copy.getWorksheet().getTable('Sales');
  imported.getColumn(0).style.fill.stops[0].color.argb = 'FF556677';
  assert.equal(imported.getColumn(1).style.fill.stops[0].color.argb, 'FF112233');
});

test('replaced column formats are live metadata while the grid waits for commit', async () => {
  const { book, sheet, table } = create();
  const qty = table.getColumn(1);
  const cell = sheet.getCell('C3');
  cell.value = 27;
  const before = book.model;
  qty.style = { font: { italic: true }, numFmt: '0.000' };
  const captured = book.model;
  const fromModel = new Workbook();
  fromModel.model = captured;
  const saved = await load(await book.xlsx.writeBuffer());
  for (const copy of [fromModel.getWorksheet(), saved]) {
    assert.deepEqual(copy.getTable('Sales').getColumn(1).style, qty.style);
    const direct = copy.getCell('C3');
    assert.equal(direct.value, 27);
    assert.equal(direct.font.bold, true);
    assert.equal(direct.numFmt, '0.00');
  }
  assert.deepEqual(before.worksheets[0].tables[0].columns[1].style, format());
  assert.deepEqual(table.metadata.columns[1].style, format());
  assert.equal(cell.value, 27);
  qty.style.numFmt = '0.0000';
  assert.equal(captured.worksheets[0].tables[0].columns[1].style.numFmt, '0.000');
  table.commit();
  assert.equal(cell.value, 4);
  assert.equal(cell.font.italic, true);
  assert.equal(cell.numFmt, '0.0000');
});

test('new and removed column formats follow the committed field during pending splices', async () => {
  const { book, table } = create();
  const name = table.getColumn(0);
  const qty = table.getColumn(1);
  table.addColumn({ name: 'Inserted', style: { font: { strike: true } } }, ['D'], 0);
  name.style = { font: { italic: true } };
  qty.style = undefined;
  const fields = () => book.model.worksheets[0].tables[0].columns;
  assert.deepEqual(
    fields().map((c) => [c.name, c.style]),
    [
      ['Name', name.style],
      ['Qty', undefined],
    ],
  );
  assert.equal(Object.hasOwn(fields()[1], 'style'), false);
  const saved = (await load(await book.xlsx.writeBuffer())).getTable('Sales');
  assert.equal(saved.getColumn(0).style.font.italic, true);
  assert.equal(saved.getColumn(1).style, undefined);
  table.removeColumns(2, 1);
  qty.style = { font: { size: -1 } };
  assert.deepEqual(fields()[1].style, format());
  table.commit();
  assert.deepEqual(
    fields().map((c) => c.name),
    ['Inserted', 'Name'],
  );
  assert.equal(fields()[0].style.font.strike, true);
  assert.equal(fields()[1].style.font.italic, true);
});

test('capture validates live column styles once and a failed capture leaves the grid intact', async () => {
  const { book, table, sheet } = create();
  const field = table.getColumn(1);
  const cell = sheet.getCell('C3');
  cell.value = 42;
  field.style = { font: { size: -1 } };
  assert.throws(() => book.model, RangeError);
  await assert.rejects(book.xlsx.writeBuffer(), RangeError);
  assert.equal(cell.value, 42);
  assert.equal(cell.font.bold, true);
  assert.deepEqual(table.metadata.columns[1].style, format());
  let reads = 0;
  field.style = {
    get numFmt() {
      reads++;
      return '0.000';
    },
  };
  assert.equal(book.model.worksheets[0].tables[0].columns[1].style.numFmt, '0.000');
  assert.equal(reads, 1);
  reads = 0;
  const saved = await load(await book.xlsx.writeBuffer());
  assert.equal(reads, 1);
  assert.equal(saved.getTable('Sales').getColumn(1).style.numFmt, '0.000');
  assert.equal(saved.getCell('C3').numFmt, '0.00');
});
