"""Independent shared-string and style input for the Node streaming reader, after npm run build."""

from datetime import datetime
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
        other = book.add_worksheet("Other")
        other.write_string("A1", "Repeated 李")
        other.hide()
        book.define_name("ReportLabel", "=Rows!$A$1")

    with ZipFile(path) as archive:
        Path(str(path) + ".xml").write_bytes(archive.read("xl/worksheets/sheet1.xml"))

        # Preserve the XlsxWriter payloads, changing only ZIP member order.
        prefix = [
            "xl/workbook.xml", "xl/sharedStrings.xml", "xl/worksheets/sheet1.xml",
            "xl/styles.xml", "xl/_rels/workbook.xml.rels", "xl/worksheets/sheet2.xml",
        ]
        with ZipFile(str(path) + ".late.xlsx", "w") as late:
            for name in dict.fromkeys(prefix + archive.namelist()):
                late.writestr(name, archive.read(name))

    styled = Path(directory, "styled.xlsx")
    with xlsxwriter.Workbook(styled, {"date_1904": True}) as book:
        sheet = book.add_worksheet("Styles")
        sheet.write_number("A1", 42, book.add_format({"bold": True, "num_format": "0.00"}))
        sheet.write_datetime("B1", datetime(2025, 1, 9), book.add_format({"num_format": "yyyy-mm-dd"}))
    with ZipFile(styled) as archive:
        Path(str(styled) + ".xml").write_bytes(archive.read("xl/worksheets/sheet1.xml"))
        Path(str(styled) + ".styles.xml").write_bytes(archive.read("xl/styles.xml"))

    run(["node", "--input-type=module", "-e", """
        import assert from 'node:assert/strict';
        import { createReadStream } from 'node:fs';
        import { Workbook, stream } from '@thegu/excelts';
        const file = process.argv[1];
        const late = new stream.xlsx.WorkbookReader(file+'.late.xlsx', {entries:'emit'});
        const timeline = [];
        const manual=new Workbook();
        manual.addWorksheet('Manual').getCell('B2').value=12;
        late.model=manual.model;
        late.on('entry',({type})=>{
          if(type==='workbook')assert.equal(late.model.worksheets[0].name,'Manual');
        });
        late.on('entry', ({type,id}) => timeline.push([type,id,!!late.workbookRels]));
        const lateRows=[];
        for await(const sheet of late)
          for await(const row of sheet)lateRows.push([sheet.name,row.getCell(1).value]);
        assert.deepEqual(late.model.sheets.map(({name,id,rId,state})=>[name,id,rId,state]),[
          ['Rows',1,'rId1',undefined],['Other',2,'rId2','hidden']
        ]);
        assert.deepEqual(late.model.definedNames,[{name:'ReportLabel',ranges:['Rows!$A$1']}]);
        assert.deepEqual(timeline,[
          ['workbook',undefined,false],['shared-strings',undefined,false],['styles',undefined,false],
          ['worksheet','2',true],['hyperlinks','1',true],['worksheet','1',true]
        ]);
        assert.deepEqual(lateRows,[['Other','Repeated 李'],['Rows','Repeated 李'],['Rows','Visit']]);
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
        const styled = process.argv[2];
        await owner.read(styled, {styles:'cache', worksheets:'ignore'});
        const originalStyles = await (await import('node:fs/promises')).readFile(styled+'.styles.xml','utf8');
        assert.equal(owner.styles.xml,originalStyles);
        assert.equal(owner.styles.toXml(null),originalStyles);
        const directStyles = new stream.xlsx.WorksheetReader({
          workbook:owner, id:1, options:{worksheets:'emit'},
          entry:createReadStream(styled+'.xml')
        });
        const styledRows=[];
        for await(const row of directStyles) styledRows.push(row);
        assert.equal(styledRows.length,1);
        assert.equal(styledRows[0].getCell(1).font.bold,true);
        assert.equal(styledRows[0].getCell(1).numFmt,'0.00');
        assert.deepEqual(styledRows[0].getCell(2).value,new Date('2025-01-09T00:00:00Z'));
    """, str(path), str(styled)], check=True)
print("XlsxWriter shared strings, rich text, hyperlinks, row events and 1904 dates passed")
