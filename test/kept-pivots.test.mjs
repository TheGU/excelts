import assert from 'node:assert/strict';
import { test } from 'node:test';
import { Workbook } from '@thegu/excelts';
import { pivotCache, pivotFile, pivotRecords, pivotTable, resave, saved } from './kept-fixture.mjs';

const books = (text) =>
  [...text['xl/workbook.xml'].matchAll(/<pivotCache cacheId="(\d+)" r:id="(\w+)"\/>/g)].map(
    ([, id, rel]) => [
      Number(id),
      new RegExp(`Id="${rel}"[^>]*Target="([^"]*)"`).exec(text['xl/_rels/workbook.xml.rels'])[1],
    ],
  );
const names = (text, folder) => Object.keys(text).filter((name) => name.startsWith(folder));
const cacheId = (text, n) =>
  Number(/ cacheId="(\d+)"/.exec(text[`xl/pivotTables/pivotTable${n}.xml`])[1]);

test('pivot tables keep their shared cache and formats', async () => {
  const { book, text } = await resave(await pivotFile());
  assert.deepEqual(names(text, 'xl/pivot').sort(), [
    'xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels',
    'xl/pivotCache/pivotCacheDefinition1.xml',
    'xl/pivotCache/pivotCacheRecords1.xml',
    'xl/pivotTables/_rels/pivotTable1.xml.rels',
    'xl/pivotTables/_rels/pivotTable2.xml.rels',
    'xl/pivotTables/pivotTable1.xml',
    'xl/pivotTables/pivotTable2.xml',
  ]);
  assert.deepEqual(books(text), [[7, 'pivotCache/pivotCacheDefinition1.xml']]);
  assert.deepEqual([cacheId(text, 1), cacheId(text, 2)], [7, 7]);
  assert.match(text['xl/worksheets/_rels/sheet2.xml.rels'], /pivotTables\/pivotTable1\.xml/);
  assert.match(text['xl/worksheets/_rels/sheet3.xml.rels'], /pivotTables\/pivotTable2\.xml/);
  assert.ok(text['xl/pivotCache/pivotCacheRecords1.xml'].endsWith(pivotRecords));
  assert.match(
    text['xl/workbook.xml'],
    /<\/sheets><calcPr [^>]*\/><pivotCaches>|<\/sheets><pivotCaches>/,
  );

  const code = (id) =>
    new RegExp(`numFmtId="${id}" formatCode="([^"]*)"`).exec(text['xl/styles.xml'])?.[1];
  const formats = (part) =>
    [...text[part].matchAll(/ numFmtId="(\d+)"/g)].map(([, id]) => code(id) ?? Number(id));
  assert.deepEqual(formats('xl/pivotTables/pivotTable1.xml'), [
    '0.0&quot; t&quot;',
    '0.00&quot; kg&quot;',
  ]);
  assert.deepEqual(formats('xl/pivotCache/pivotCacheDefinition1.xml'), [0, '0.0&quot; t&quot;']);
  const differentials = text['xl/styles.xml'].match(/<dxf>.*?<\/dxf>/g);
  const used = [...text['xl/pivotTables/pivotTable2.xml'].matchAll(/<format( dxfId="(\d+)")?>/g)];
  assert.match(differentials[used[0][2]], /<b\/><color rgb="FFC00000"\/>/);
  // The other one names a format that the file does not have.
  assert.equal(used[1][1], undefined);
  assert.equal(differentials.length, 1);
  // A second save gives the same, and so does another load.
  assert.deepEqual((await saved(book)).text, text);
  assert.deepEqual((await resave((await saved(book)).bytes)).text, text);

  const plain = (await saveWith(book, { useStyles: false })).text;
  assert.doesNotMatch(plain['xl/pivotTables/pivotTable1.xml'], /dxfId|numFmtId="1/);
});
async function saveWith(book, options) {
  const { unzipSync, strFromU8 } = await import('fflate');
  const files = unzipSync(await book.xlsx.writeBuffer(options));
  return {
    text: Object.fromEntries(Object.entries(files).map(([name, v]) => [name, strFromU8(v)])),
  };
}

test('two caches never share an ID', async () => {
  const separate = {
    parts: {
      pivotTable1: pivotTable('PivotTable1', 3),
      pivotTable2: pivotTable('PivotTable2', 3),
      pivotTable3: pivotTable('PivotTable3', 4),
      pivotCacheDefinition1: pivotCache().replace(' r:id="rId1"', ''),
      pivotCacheDefinition2: pivotCache().replace(' r:id="rId1"', ' refreshOnLoad="1"'),
    },
    below: {
      pivotTable1: [['rId1', 'pivotCacheDefinition', 'pivotCacheDefinition1']],
      pivotTable2: [['rId1', 'pivotCacheDefinition', 'pivotCacheDefinition2']],
      pivotTable3: [['rId1', 'pivotCacheDefinition', 'pivotCacheDefinition2']],
    },
    tables: [['pivotTable1', 'pivotTable2'], ['pivotTable3']],
    caches: { 3: 'pivotCacheDefinition1', 4: 'pivotCacheDefinition2' },
  };
  const { text } = await resave(await pivotFile(separate));
  assert.deepEqual(
    books(text).map(([id]) => id),
    [3, 4],
  );
  // Every table names the ID of the cache that it uses.
  assert.deepEqual(
    [1, 2, 3].map((n) => cacheId(text, n)),
    [3, 4, 4],
  );
  assert.equal(names(text, 'xl/pivotCache/pivotCacheDefinition').length, 2);
});

test('a pivot table without a usable cache is left out', async () => {
  const load = async (parts, below) => {
    const all = {
      pivotTable1: pivotTable('PivotTable1', 7),
      pivotTable2: pivotTable('PivotTable2', 7),
      pivotCacheDefinition1: pivotCache(),
      pivotCacheRecords1: pivotRecords,
      pivotCacheDefinition2: pivotCache().replace(' r:id="rId1"', ''),
      ...parts,
    };
    const { text } = await resave(
      await pivotFile({
        parts: all,
        below: {
          pivotTable1: [['rId1', 'pivotCacheDefinition', 'pivotCacheDefinition1']],
          pivotTable2: [['rId1', 'pivotCacheDefinition', 'pivotCacheDefinition2']],
          pivotCacheDefinition1: [['rId1', 'pivotCacheRecords', 'pivotCacheRecords1']],
          ...below,
        },
      }),
    );
    const tables = names(text, 'xl/pivotTables/pivotTable').map(
      (name) => / name="(\w+)"/.exec(text[name])[1],
    );
    assert.equal(books(text).length, tables.length);
    return tables;
  };
  assert.deepEqual(await load({}), ['PivotTable1', 'PivotTable2']);
  const external = `<worksheetSource r:id="rId1" ref="A1:B4" sheet="Data"/>`;
  const cases = {
    'no cache': [{}, { pivotTable1: [] }],
    'missing cache': [{}, { pivotTable1: [['rId1', 'pivotCacheDefinition', 'none.xml']] }],
    'two caches': [
      {},
      {
        pivotTable1: [
          ['rId1', 'pivotCacheDefinition', 'pivotCacheDefinition1'],
          ['rId2', 'pivotCacheDefinition', 'pivotCacheDefinition2'],
        ],
      },
    ],
    'external data': [{ pivotCacheDefinition1: pivotCache('', 'external') }],
    'another workbook': [
      { pivotCacheDefinition1: pivotCache(external) },
      {
        pivotCacheDefinition1: [
          ['rId1', 'externalLinkPath', 'https://example.org/b.xlsx', 'External'],
        ],
      },
    ],
    'missing records': [{}, { pivotCacheDefinition1: [] }],
    'broken records': [{ pivotCacheRecords1: pivotRecords.slice(0, -5) }],
    'broken table': [{ pivotTable1: '<!DOCTYPE x>' + pivotTable('PivotTable1', 7) }],
    'no cache ID': [{ pivotTable1: pivotTable('PivotTable1', 7).replace(' cacheId="7"', '') }],
    'wrong cache ID': [{ pivotTable1: pivotTable('PivotTable1', '7x') }],
    'large cache ID': [{ pivotTable1: pivotTable('PivotTable1', 2 ** 32) }],
    'no cache source': [
      { pivotCacheDefinition1: pivotCache().replace(/<cacheSource.*<\/cacheSource>/, '') },
    ],
  };
  for (const [name, [parts, below]] of Object.entries(cases))
    assert.deepEqual(await load(parts, below), ['PivotTable2'], name);
});

test('conditional formats of a pivot table stay with the cells only', async () => {
  const rules = `<conditionalFormats count="1"><conditionalFormat priority="1"><pivotAreas count="1"><pivotArea type="data"/></pivotAreas></conditionalFormat></conditionalFormats>`;
  const { text } = await resave(
    await pivotFile({
      parts: {
        pivotTable1: pivotTable('PivotTable1', 7, rules),
        pivotTable2: pivotTable('PivotTable2', 7),
        pivotCacheDefinition1: pivotCache(),
        pivotCacheRecords1: pivotRecords,
      },
    }),
  );
  assert.doesNotMatch(text['xl/pivotTables/pivotTable1.xml'], /conditionalFormat/);
  assert.match(text['xl/pivotTables/pivotTable1.xml'], /<\/formats><pivotTableStyleInfo/);
});

test('formats of pivot tables count as styles', async () => {
  const least = async (bytes) => {
    for (let maxStyles = 1; ; maxStyles++) {
      const load = new Workbook().xlsx.load(bytes, { limits: { maxStyles } });
      const error = await load.then(
        () => undefined,
        (reason) => reason,
      );
      if (!error) return maxStyles;
      assert.equal(error.limit, 'maxStyles');
    }
  };
  const none = await pivotFile({ tables: [], parts: {}, below: {}, caches: {} });
  assert.equal((await least(await pivotFile())) - (await least(none)), 2);
});

test('removed and reordered sheets take their pivot tables along', async () => {
  const { book } = await resave(await pivotFile());
  const [data, first, second] = book.worksheets;
  first.orderNo = 9;
  book.removeWorksheet(second.id);
  const { text } = await saved(book);
  assert.deepEqual(names(text, 'xl/pivotTables/pivotTable'), ['xl/pivotTables/pivotTable1.xml']);
  assert.equal(books(text).length, 1);
  book.removeWorksheet(first.id);
  const none = await saved(book);
  assert.equal(names(none.text, 'xl/pivot').length, 0);
  assert.doesNotMatch(none.text['xl/workbook.xml'], /pivotCaches/);
  assert.equal(data.name, 'Data');
});
