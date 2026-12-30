import { strict as assert } from 'node:assert';
import test from 'node:test';
import { ModelContainer, Workbook } from '@thegu/excelts';
import { strToU8, unzipSync, zipSync } from 'fflate';

function fixture() {
  const book = new Workbook();
  book.creator = 'Ada & 李';
  book.lastModifiedBy = 'Editor';
  book.company = 'Company <A>';
  const sheet = book.addWorksheet('A & B');
  sheet.addRow(['shared', 7]);
  sheet.getCell('A1').font = { bold: true };
  sheet.getCell('B1').note = 'Note';
  sheet.addTable({
    name: 'Products',
    ref: 'A3',
    columns: [{ name: 'Product' }],
    rows: [['shared']],
  });
  sheet.addImage(book.addImage({ extension: 'png', base64: 'AQID' }), 'C1:D3');
  book.addWorksheet('Hidden', { state: 'hidden' }).addRow(['shared']);
  book.model = {
    ...book.model,
    themes: {
      theme1:
        '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:clrScheme/><a:fontScheme/><a:fmtScheme/></a:themeElements></a:theme>',
    },
  };
  return book;
}
function capture() {
  const files = {};
  return {
    files,
    append(data, { name }) {
      assert.equal(Object.hasOwn(files, name), false, 'Duplicate ' + name);
      if (name.startsWith('xl/media/')) assert.ok(data instanceof Uint8Array);
      else assert.equal(typeof data, 'string', name);
      files[name] = typeof data === 'string' ? strToU8(data) : data;
    },
  };
}
async function assemble(xlsx, model) {
  const zip = capture();
  for (const method of [
    'addContentTypes',
    'addOfficeRels',
    'addWorkbookRels',
    'addWorksheets',
    'addSharedStrings',
    'addDrawings',
    'addTables',
    'addThemes',
    'addStyles',
    'addMedia',
    'addApp',
    'addCore',
    'addWorkbook',
  ]) {
    const output = xlsx[method](zip, model);
    if (method === 'addTables' || method === 'addDrawings') assert.equal(output, undefined);
    else assert.ok(output instanceof Promise);
    await output;
  }
  return zip.files;
}
test('prepared parts assemble the same package as the document writer on either adapter', async () => {
  const book = fixture();
  for (const { xlsx } of [book, new ModelContainer(book.model)]) {
    for (const options of [{}, { useStyles: false, useSharedStrings: false }]) {
      const model = book.model;
      assert.equal(xlsx.prepareModel(model, options), undefined);
      assert.equal(model.media[0].name, 'image1');
      assert.equal(model.useStyles, options.useStyles ?? true);
      assert.equal(model.useSharedStrings, options.useSharedStrings ?? true);
      const files = await assemble(xlsx, model);
      assert.deepEqual(files, { ...unzipSync(await book.xlsx.writeBuffer(options)) });
      const copy = await new Workbook().xlsx.load(zipSync(files));
      assert.equal(copy.getWorksheet(1).getTable('Products').rows[0][0], 'shared');
      assert.equal(copy.getWorksheet(1).getCell('B1').note, 'Note');
      assert.equal(copy.getWorksheet(1).getImages()[0].imageId, 0);
      assert.equal(copy.getWorksheet(2).state, 'hidden');
      assert.deepEqual([...copy.getImage(0).buffer], [1, 2, 3]);
    }
  }
});
test('part preparation snapshots state and isolates interleaved exports and sink mutations', async () => {
  const book = fixture(),
    { xlsx } = book;
  const first = book.model,
    second = book.model;
  xlsx.prepareModel(first, {});
  first.worksheets[0].name = 'Next';
  xlsx.prepareModel(second, { useSharedStrings: false });
  const target = capture();
  await xlsx.addMedia(target, first);
  target.files['xl/media/image1.png'].fill(0);
  const files = await assemble(xlsx, first);
  assert.deepEqual([...files['xl/media/image1.png']], [1, 2, 3]);
  assert.ok(files['xl/sharedStrings.xml']);
  assert.equal((await assemble(xlsx, second))['xl/sharedStrings.xml'], undefined);
  assert.equal((await new Workbook().xlsx.load(zipSync(files))).getWorksheet(1).name, 'A & B');
  xlsx.prepareModel(first, {});
  const next = await assemble(xlsx, first);
  assert.equal((await new Workbook().xlsx.load(zipSync(next))).getWorksheet(1).name, 'Next');
  assert.equal(book.getWorksheet(1).name, 'A & B');
});
test('direct metadata and package relationships append once and surface errors', async () => {
  const { xlsx } = new Workbook();
  const target = capture();
  await xlsx.addOfficeRels(target);
  await xlsx.addCore(target, { creator: 'Editor <B>' });
  await xlsx.addApp(target, { worksheets: [{ name: 'A & B' }], manager: 'QA' });
  const xml = (name) => new TextDecoder().decode(target.files[name]);
  assert.match(xml('docProps/core.xml'), /Editor &lt;B&gt;/);
  assert.match(xml('docProps/app.xml'), /<vt:lpstr>A &amp; B<\/vt:lpstr>/);
  assert.match(xml('_rels/.rels'), /Target="xl\/workbook.xml"/);
  const sink = {
    append() {
      throw new Error('write failed');
    },
  };
  await assert.rejects(xlsx.addOfficeRels(sink), /write failed/);
  await assert.rejects(xlsx.addCore(sink, { modified: new Date(NaN) }), /metadata date/);
  await assert.rejects(xlsx.addApp(sink, { company: {} }), /document property/);
  await assert.rejects(
    xlsx.addMedia(
      {
        append: async () => {
          throw new Error('rejected');
        },
      },
      fixture().model,
    ),
    /rejected/,
  );
});
test('reject invalid model, paths and options before forwarding any parts', async () => {
  const book = fixture(),
    model = book.model;
  const sink = capture();
  assert.throws(() => book.xlsx.prepareModel(model, { useStyles: 1 }), TypeError);
  model.media[0] = { type: 'image', extension: 'png', filename: 'local.png' };
  assert.throws(() => book.xlsx.prepareModel(model, {}), /embedded/);
  await assert.rejects(book.xlsx.addMedia(sink, model), /embedded/);
  const invalid = book.model;
  invalid.worksheets[0].id = '../other';
  await assert.rejects(book.xlsx.addWorksheets(sink, invalid), /worksheet ID/);
  assert.throws(() => book.xlsx.addTables(sink, invalid), /worksheet ID/);
  assert.deepEqual(sink.files, {});
});
