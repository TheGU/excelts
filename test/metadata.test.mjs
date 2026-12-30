import test from 'node:test';
import { runInNewContext } from 'node:vm';
import assert from 'node:assert/strict';
import { Workbook, XlsxReadError, ModelContainer, stream } from '@thegu/excelts';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

const props = {
  creator: 'Ada & 李',
  lastModifiedBy: 'Editor',
  title: 'Test <workbook>',
  subject: '_x0041_',
  description: 'One\nTwo',
  keywords: 'test',
  category: 'Report',
  language: 'th-TH',
  revision: 42,
  contentStatus: 'QA & <Draft>',
  company: 'Company',
  manager: 'Manager',
  created: new Date('2022-01-01T12:00:00Z'),
  modified: new Date('2024-02-29T12:00:00Z'),
  lastPrinted: new Date('2024-01-02T12:00:00Z'),
};
const views = [
  { x: -15, y: 20, width: 14000, height: 8000, activeTab: 1, firstSheet: 0, visibility: 'visible' },
];
function sample() {
  const book = Object.assign(new Workbook(), props, {
    views,
    calcProperties: { fullCalcOnLoad: false },
  });
  book.addWorksheet('One');
  book.addWorksheet('Two');
  return book;
}
test('core and app properties, windows and calculation preferences survive XLSX load', async () => {
  const bytes = await sample().xlsx.writeBuffer();
  const copy = await new Workbook().xlsx.load(bytes);
  for (const [key, value] of Object.entries(props)) assert.deepEqual(copy[key], value, key);
  assert.deepEqual(copy.views, views);
  assert.equal(copy.calcProperties.fullCalcOnLoad, false);
  const parts = unzipSync(bytes);
  assert.match(strFromU8(parts['xl/workbook.xml']), /xWindow="-15".*windowWidth="14000"/);
  assert.match(strFromU8(parts['docProps/core.xml']), /xsi:type="dcterms:W3CDTF"/);
});
test('a detached workbook keeps dates shared by properties, cells, formula results and validation bounds', async () => {
  const book = sample();
  const date = new Date('2022-01-01T08:30:00Z');
  book.created = book.modified = book.lastPrinted = book.revision = date;
  const [first, second] = book.worksheets;
  first.getCell('A1').value = date;
  second.getCell('D4').value = { formula: 'One!A1', result: date };
  second.getCell('E4').value = new Date(date);
  second.getCell('F4').dataValidation = { type: 'date', operator: 'greaterThan', formulae: [date] };
  const model = book.model;
  assert.notEqual(model.created, date);
  assert.equal(model.created, model.modified);
  assert.equal(model.created, model.lastPrinted);
  assert.equal(model.created, model.revision);
  assert.equal(model.created, model.worksheets[0].rows[0].cells[0].value);
  const copy = new Workbook();
  copy.model = model;
  const [one, two] = copy.worksheets;
  const bound = two.getCell('F4').dataValidation.formulae[0];
  bound.setUTCFullYear(2025);
  for (const owner of [
    copy.created,
    copy.modified,
    copy.lastPrinted,
    copy.revision,
    one.getCell('A1').value,
    two.getCell('D4').result,
  ])
    assert.equal(owner, bound);
  assert.equal(two.getCell('E4').value.getUTCFullYear(), 2022);
  assert.equal(model.created.getUTCFullYear(), 2022);
  assert.equal(date.getUTCFullYear(), 2022);
  const saved = await new Workbook().xlsx.load(await copy.xlsx.writeBuffer());
  assert.equal(saved.revision, bound.toISOString());
  for (const owner of [
    saved.created,
    saved.modified,
    saved.lastPrinted,
    saved.getWorksheet('One').getCell('A1').value,
    saved.getWorksheet('Two').getCell('D4').result,
  ])
    assert.deepEqual(owner, bound);
});

test('an early document date is also a valid cell date and a bad one keeps the target', () => {
  const book = sample();
  const held = book.getWorksheet('One');
  held.getCell('A1').value = new Date('2022-01-01T00:00:00Z');
  book.created = new Date('1850-01-01T00:00:00Z');
  const model = book.model;
  model.worksheets[0].rows[0].cells[0].value = model.created;
  book.model = model;
  assert.equal(book.getWorksheet('One').getCell('A1').value.getUTCFullYear(), 1850);
  const replaced = book.getWorksheet('One');
  assert.equal(book.created.getUTCFullYear(), 1850);
  const invalid = book.model;
  invalid.lastPrinted = invalid.modified = new Date(NaN);
  assert.throws(() => {
    book.model = invalid;
  }, /date/i);
  assert.equal(book.getWorksheet('One'), replaced);
});

test('a bad metadata field is skipped without losing the others', async () => {
  const parts = unzipSync(await sample().xlsx.writeBuffer());
  const name = 'docProps/core.xml';
  parts[name] = strToU8(
    strFromU8(parts[name]).replace(props.created.toISOString(), 'privateMarker'),
  );
  const copy = await new Workbook().xlsx.load(zipSync(parts));
  assert.notDeepEqual(copy.created, props.created);
  assert.ok(Number.isFinite(copy.created.getTime()));
  assert.deepEqual(copy.modified, props.modified);
  assert.equal(copy.creator, props.creator);
  assert.ok(copy.getWorksheet('One'));
});
test('new document metadata defaults match ExcelJS and export Unknown authors without changing the workbook', async () => {
  const book = new Workbook();
  const empty = ['title', 'subject', 'description', 'keywords', 'category', 'company', 'manager'];
  for (const key of empty) assert.equal(book[key], '', key);
  assert.equal(book.creator, undefined);
  assert.equal(book.lastModifiedBy, undefined);
  book.addWorksheet();

  const model = book.model;
  assert.equal(model.creator, 'Unknown');
  assert.equal(model.lastModifiedBy, 'Unknown');
  const before = Object.fromEntries(['creator', 'lastModifiedBy'].map((key) => [key, book[key]]));
  const parts = unzipSync(await book.xlsx.writeBuffer());
  const core = strFromU8(parts['docProps/core.xml']);
  assert.match(core, /<dc:creator>Unknown<\/dc:creator>/);
  assert.match(core, /<cp:lastModifiedBy>Unknown<\/cp:lastModifiedBy>/);
  assert.deepEqual(
    Object.fromEntries(['creator', 'lastModifiedBy'].map((key) => [key, book[key]])),
    before,
  );

  for (const key of ['creator', 'lastModifiedBy']) {
    book[key] = '';
    assert.equal(book.model[key], 'Unknown', `${key} model fallback`);
    const xml = strFromU8(unzipSync(await book.xlsx.writeBuffer())['docProps/core.xml']);
    assert.match(
      xml,
      key === 'creator'
        ? /<dc:creator>Unknown<\/dc:creator>/
        : /<cp:lastModifiedBy>Unknown<\/cp:lastModifiedBy>/,
    );
    assert.equal(book[key], '');
  }
});
test('absent document property parts clear previous values', async () => {
  const dest = sample();
  const absent = new Workbook();
  absent.addWorksheet();
  const parts = unzipSync(await absent.xlsx.writeBuffer());
  delete parts['docProps/core.xml'];
  delete parts['docProps/app.xml'];
  parts['_rels/.rels'] = strToU8(
    strFromU8(parts['_rels/.rels']).replace(
      /<Relationship\b[^>]*Target="docProps\/(?:core|app)\.xml"[^>]*\/>/g,
      '',
    ),
  );
  parts['[Content_Types].xml'] = strToU8(
    strFromU8(parts['[Content_Types].xml']).replace(
      /<Override\b[^>]*PartName="\/docProps\/(?:core|app)\.xml"[^>]*\/>/g,
      '',
    ),
  );
  await dest.xlsx.load(zipSync(parts));
  for (const key of [
    'creator',
    'lastModifiedBy',
    'title',
    'subject',
    'description',
    'keywords',
    'category',
    'language',
    'revision',
    'contentStatus',
    'company',
    'manager',
    'lastPrinted',
  ]) {
    assert.equal(dest[key], undefined, key);
  }
});
test('invalid workbook views and metadata dates reject export', async () => {
  const source = new Workbook();
  source.addWorksheet();
  for (const view of [{ x: NaN }, { width: -10 }, { activeTab: 1.5 }, { visibility: 'invalid' }]) {
    source.views = [view];
    await assert.rejects(source.xlsx.writeBuffer(), RangeError);
  }
  source.views = [];
  source.created = new Date(NaN);
  await assert.rejects(source.xlsx.writeBuffer(), RangeError);
});

test('revision labels preserve significant characters and use safe numeric values only', async () => {
  for (const revision of [0, 42, '0020', '9007199254740993', 'QA & <draft>', '_x0001_', '']) {
    const book = sample();
    book.revision = revision;
    const model = book.model;
    assert.equal(model.revision, revision);
    const copy = await new Workbook().xlsx.load(await new ModelContainer(model).xlsx.writeBuffer());
    assert.equal(copy.revision, revision);
    assert.equal(copy.model.language, props.language);
    assert.equal(copy.model.contentStatus, props.contentStatus);
  }
});
test('date revisions are detached in models and exported as precise UTC text', async () => {
  const book = sample();
  const original = new Date('2024-02-29T02:03:04.123Z');
  book.model = { ...book.model, revision: original };
  book.model.revision.setTime(0);
  assert.deepEqual(book.revision, original);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(copy.revision, original.toISOString());
  for (const revision of [new Date(NaN), Infinity, {}, false]) {
    assert.throws(() => {
      book.model = { ...book.model, revision };
    });
    assert.deepEqual(book.revision, original);
    await assert.rejects(
      book.xlsx.addCore(
        {
          append() {
            assert.fail('bad metadata written');
          },
        },
        { revision },
      ),
      TypeError,
    );
  }
});
test('streaming and prepared core properties retain language, revision and status', async () => {
  const writer = Object.assign(new stream.xlsx.WorkbookWriter(), props);
  writer.addWorksheet('First').addRow(['OK']).commit();
  await writer.commit();
  const copy = await new Workbook().xlsx.load(writer.stream.read());
  assert.equal(copy.language, props.language);
  assert.equal(copy.revision, props.revision);
  assert.equal(copy.contentStatus, props.contentStatus);
  const model = copy.model;
  copy.xlsx.prepareModel(model, {});
  let xml;
  await copy.xlsx.addCore(
    {
      append(text) {
        xml = text;
      },
    },
    model,
  );
  assert.match(xml, /<dc:language>th-TH<\/dc:language>/);
  assert.match(xml, /<cp:revision>42<\/cp:revision>/);
  assert.match(xml, /QA &amp; &lt;Draft&gt;/);
});

test('workbook models accept genuine dates from a separate JavaScript context', () => {
  const foreign = runInNewContext('new Date("2024-05-03T00:00:00Z")');
  assert.equal(foreign instanceof Date, false);
  const book = sample();
  book.created = book.modified = book.lastPrinted = book.revision = foreign;
  const model = book.model;
  assert.ok(model.created instanceof Date);
  assert.equal(model.created.getTime(), foreign.getTime());
  for (const date of [model.modified, model.lastPrinted, model.revision])
    assert.equal(date, model.created);
  foreign.setUTCFullYear(2026);
  assert.equal(model.created.getUTCFullYear(), 2024);
  for (const value of [
    runInNewContext('new Date(NaN)'),
    { getTime: () => 0, [Symbol.toStringTag]: 'Date' },
    '2024-05-03',
    0,
  ]) {
    book.created = value;
    assert.throws(() => book.model, /workbook date/i);
  }
});

test('unset and primitive document properties are written as ExcelJS writes them', async () => {
  const book = new Workbook();
  book.addWorksheet('S');
  Object.assign(book, {
    creator: null,
    lastModifiedBy: 0,
    title: 2024,
    subject: false,
    company: null,
    manager: 0,
    revision: null,
    created: null,
    modified: null,
    lastPrinted: null,
  });
  const bytes = await book.xlsx.writeBuffer();
  const parts = unzipSync(bytes);
  const core = strFromU8(parts['docProps/core.xml']);
  assert.match(core, /<dc:creator>Unknown<\/dc:creator>/);
  assert.match(core, /<cp:lastModifiedBy>Unknown<\/cp:lastModifiedBy>/);
  assert.match(core, /<dc:title>2024<\/dc:title><dc:subject>false<\/dc:subject>/);
  assert.match(core, /<dcterms:created[^>]*>\d{4}-/);
  assert.match(core, /<dcterms:modified[^>]*>\d{4}-/);
  assert.doesNotMatch(core, /lastPrinted|cp:revision/);
  assert.match(strFromU8(parts['docProps/app.xml']), /<Company><\/Company><Manager>0<\/Manager>/);
  const copy = new Workbook();
  copy.model = book.model;
  assert.equal(copy.title, 2024);
  assert.equal(copy.company, null);
  assert.ok(copy.created instanceof Date);
  // ExcelJS cannot write these.
  for (const value of [null, NaN, {}]) {
    book.title = value;
    await assert.rejects(book.xlsx.writeBuffer(), /Invalid document property/, String(value));
  }
});
