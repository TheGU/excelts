import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from 'excelts';

const decode = (bytes) => new TextDecoder().decode(bytes);

function workbook() {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  sheet.addRow([1, 'Ada']);
  sheet.addRow([2, 'Ben']);
  return book;
}

test('CSV transforms support object maps, pair lists, headers and quote maps', async () => {
  const book = workbook();
  const transform = (row) => ({ id: row[0], name: row[1] });
  const pairs = (row) => [
    ['id', row[0]],
    ['name', row[1]],
  ];
  for (const map of [transform, pairs]) {
    assert.equal(
      decode(
        await book.csv.writeBuffer({
          formatterOptions: {
            headers: true,
            quoteColumns: { name: true },
            transform: map,
          },
        }),
      ),
      'id,"name"\n1,"Ada"\n2,"Ben"',
    );
  }
  assert.equal(
    decode(
      await book.csv.writeBuffer({
        formatterOptions: {
          headers: ['name', 'id'],
          quoteColumns: { name: true },
          transform,
        },
      }),
    ),
    '"name",id\n"Ada",1\n"Ben",2',
  );
  assert.equal(
    decode(
      await book.csv.writeBuffer({
        formatterOptions: {
          headers: ['name', 'id'],
          transform: pairs,
        },
      }),
    ),
    'name,id\n1,Ada\n2,Ben',
  );
});

test('CSV callback transforms can omit rows and propagate errors', async () => {
  const book = workbook();
  const skipped = await book.csv.writeBuffer({
    formatterOptions: {
      transform(row, done) {
        done(null, row[0] === 1 ? undefined : row);
      },
    },
  });
  assert.equal(decode(skipped), '2,Ben');
  await assert.rejects(
    book.csv.writeBuffer({
      formatterOptions: {
        transform(_row, done) {
          done(new Error('transform failed'));
        },
      },
    }),
    /transform failed/,
  );
});

test('CSV transform rejects invalid results and quote map inputs', async () => {
  const book = workbook();
  await assert.rejects(
    book.csv.writeBuffer({
      formatterOptions: {
        transform() {
          return 42;
        },
      },
    }),
  );
  await assert.rejects(
    book.csv.writeBuffer({
      formatterOptions: {
        quoteColumns: 'name',
        transform: (row) => row,
      },
    }),
  );
});

test('inferred columns remain in order, skip null results and exclude inherited values', async () => {
  const book = workbook();
  const write = async (formatterOptions) =>
    decode(await book.csv.writeBuffer({ formatterOptions }));
  assert.equal(
    await write({ transform: ([id, name]) => (id === 1 ? { id, name } : { name, id, extra: 1 }) }),
    '1,Ada\n2,Ben',
  );
  assert.equal(await write({ transform: () => null, headers: ['h'] }), '');
  assert.equal(
    await write({ transform: () => null, headers: ['h'], alwaysWriteHeaders: true }),
    'h',
  );
  assert.equal(
    await write({ headers: ['toString', 'name'], transform: async ([, name]) => ({ name }) }),
    'toString,name\n,Ada\n,Ben',
  );
  await assert.rejects(
    write({
      transform: async (_row, _done) => {
        throw new Error('async callback failed');
      },
    }),
    /async callback failed/,
  );
});
