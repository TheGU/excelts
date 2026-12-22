import assert from 'node:assert/strict';

function fixture(Excel) {
  const workbook = new Excel.Workbook();
  workbook.creator = 'browser global check';
  const sheet = workbook.addWorksheet('Records');
  sheet.getCell('A1').value = 'shared text';
  sheet.getCell('B1').value = 'shared text';
  sheet.getCell('C1').value = {
    richText: [{ text: 'formatted ' }, { text: 'content', font: { bold: true } }],
  };
  sheet.getCell('D1').value = { formula: '1+1', result: 2 };
  sheet.getCell('A2').value = 12.5;
  sheet.getCell('A2').numFmt = '0.00';
  sheet.mergeCells('F1:G1');
  sheet.getCell('F1').value = 'merged';
  return workbook;
}

function check(workbook) {
  assert.equal(workbook.creator, 'browser global check');
  assert.deepEqual(
    Array.from(workbook.worksheets, (sheet) => sheet.name),
    ['Records'],
  );
  const sheet = workbook.getWorksheet('Records');
  assert.equal(sheet.getCell('A1').value, 'shared text');
  assert.equal(sheet.getCell('B1').value, 'shared text');
  assert.equal(sheet.getCell('C1').text, 'formatted content');
  assert.deepEqual(
    Array.from(sheet.getCell('C1').value.richText, (part) => part.text),
    ['formatted ', 'content'],
  );
  assert.equal(sheet.getCell('C1').value.richText[1].font.bold, true);
  assert.deepEqual(
    [sheet.getCell('D1').value.formula, sheet.getCell('D1').value.result],
    ['1+1', 2],
  );
  assert.equal(sheet.getCell('A2').value, 12.5);
  assert.equal(sheet.getCell('A2').numFmt, '0.00');
  assert.equal(sheet.getCell('G1').value, 'merged');
  assert.equal(sheet.getCell('G1').master.address, 'F1');
}

// Each reader gets an independent copy in its own realm.
export async function browserTransfers(libraries) {
  const constructors = new Set(libraries.map(({ api }) => api.Workbook));
  assert.equal(constructors.size, libraries.length, 'expected independent bundle instances');
  let transfers = 0;
  for (const writer of libraries) {
    const bytes = await fixture(writer.api).xlsx.writeBuffer();
    for (const reader of libraries) {
      try {
        const book = new reader.api.Workbook();
        await book.xlsx.load(reader.Bytes.from(bytes));
        check(book);
        transfers++;
      } catch (cause) {
        throw new Error(writer.filename + ' -> ' + reader.filename + ' XLSX transfer failed', {
          cause,
        });
      }
    }
  }
  return transfers;
}
