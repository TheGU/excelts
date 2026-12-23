"""Independent shared-string input for the Node streaming reader, after npm run build."""

from pathlib import Path
from subprocess import run
from tempfile import TemporaryDirectory
from zipfile import ZipFile

import xlsxwriter

with TemporaryDirectory() as directory:
    path = Path(directory, "shared.xlsx")
    with xlsxwriter.Workbook(path) as book:
        sheet = book.add_worksheet("Rows")
        sheet.write_string("A1", "Repeated 李")
        sheet.write_string("B1", "Repeated 李")
        sheet.write_rich_string("C1", book.add_format({"bold": True}), "Name", " 梅")
        sheet.write_url("A4", "https://example.org/report", string="Visit")
        book.add_worksheet("Other").write_string("A1", "Repeated 李")

    with ZipFile(path) as archive:
        Path(str(path) + ".xml").write_bytes(archive.read("xl/worksheets/sheet1.xml"))

    run(["node", "--input-type=module", "-e", """
        import assert from 'node:assert/strict';
        import { createReadStream } from 'node:fs';
        import { stream } from 'excelts';
        const file = process.argv[1];
        const options = { sharedStrings: 'emit', hyperlinks: 'emit', worksheets: 'emit' };
        const rows = [], refs = [], callbacks = [], order = [];
        const reader = new stream.xlsx.WorkbookReader(file, options);
        const done = reader.read();
        reader.on('shared-strings', value => callbacks.push(value));
        reader.on('worksheet', sheet => {
          assert.equal(reader.stream.path,file);
          assert.equal(typeof sheet.iterator[Symbol.asyncIterator],'function');
          sheet.on('row', row => rows.push([sheet.name, row.number, ...row.values.slice(1).map(v => v.sharedString)]));
          sheet.on('hyperlink', link => refs.push(link.ref));
        });
        reader.on('end', () => order.push('end'));
        reader.on('finished', () => order.push('finished'));
        await done;
        assert.equal(reader.stream.readableEnded,true);
        const targets=reader.workbookRels.filter(rel=>rel.Type.endsWith('/worksheet')).map(rel=>rel.Target);
        assert.deepEqual(targets,['worksheets/sheet1.xml','worksheets/sheet2.xml']);
        assert.deepEqual(rows, [['Rows',1,0,0,1],['Rows',4,2],['Other',1,0]]);
        assert.deepEqual(refs, ['A4']);
        assert.deepEqual(order, ['end','finished']);
        assert.deepEqual(callbacks.map(item => item.index), [0,1,2]);
        assert.equal(callbacks[0].text, 'Repeated 李');
        assert.equal(callbacks[1].text.richText[0].font.bold, true);
        assert.equal(callbacks[1].text.richText.map(run=>run.text).join(''), 'Name 梅');
        assert.equal(callbacks[2].text, 'Visit');
        const owner = new stream.xlsx.WorkbookReader(file, { sharedStrings:'cache' });
        await owner.read();
        for (const workbook of [reader, owner]) {
          const direct = new stream.xlsx.WorksheetReader({
            workbook, id: 1, iterator: createReadStream(file + '.xml',{encoding:'utf8',highWaterMark:31}),
            options:{worksheets:'emit'}
          });
          const observed=[];
          for await (const row of direct) observed.push([row.number,...row.values.slice(1)]);
          if (workbook===reader) {
            assert.deepEqual(observed,[
              [1,{sharedString:0},{sharedString:0},{sharedString:1}],
              [4,{sharedString:2}]
            ]);
          } else {
            assert.deepEqual(observed[0].slice(0,3), [1,'Repeated 李','Repeated 李']);
            assert.equal(observed[0][3].richText[0].font.bold,true);
            assert.equal(observed[0][3].richText.map(run=>run.text).join(''),'Name 梅');
            assert.deepEqual(observed[1],[4,'Visit']);
          }
        }
        const parsed = [];
        const input = createReadStream(file, {highWaterMark: 127});
        for await (const {eventType, value} of new stream.xlsx.WorkbookReader(input, options).parse())
          if (eventType === 'shared-strings') parsed.push(value);
        assert.deepEqual(parsed, callbacks);
    """, str(path)], check=True)
print("XlsxWriter shared strings, rich text, hyperlinks and row events passed")
