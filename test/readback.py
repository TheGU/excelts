"""Run from the repository root after npm run build, using openpyxl 3.1.5."""

import csv
import warnings
import xml.etree.ElementTree as ET
from datetime import datetime, time, timezone
from io import BytesIO
from pathlib import Path
from subprocess import run
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.formatting.rule import DataBarRule
from openpyxl.styles.numbers import BUILTIN_FORMATS
from openpyxl.writer.theme import theme_xml
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.utils import quote_sheetname
from openpyxl.utils.datetime import to_excel
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.filters import AutoFilter, CustomFilter, CustomFilters, DateGroupItem, FilterColumn, Filters, SortCondition
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.table import Table, TableColumn, TableFormula, TableStyleInfo

with TemporaryDirectory() as directory:
    target = Path(directory, "report.xlsx")
    edited = Path(directory, "edited.xlsx")
    styled = Path(directory, "orders.xlsx")
    incoming = Path(directory, "incoming.xlsx")
    outgoing = Path(directory, "outgoing.xlsx")
    csv_in = Path(directory, "input.csv")
    csv_out = Path(directory, "output.csv")
    scoped = Workbook()
    scoped.active.title = "O'Brien"
    scoped.create_sheet("East")
    for tab, value in zip(scoped, [3, 4]):
        tab["A1"] = value
        tab["B1"] = "=Rate*2"
        tab.defined_names.add(DefinedName("Rate", attr_text=quote_sheetname(tab.title) + "!$A$1",
                                         hidden=tab.title == "East", comment="Tax & fee"))
    scoped.active.defined_names.add(DefinedName("Peer", attr_text="'East'!$A$1"))
    scoped["East"]["A3"] = 5
    scoped.defined_names.add(DefinedName("Rate", attr_text="'East'!$A$3", hidden=True, comment="Global & only"))
    scoped.defined_names.add(DefinedName("Amount", attr_text="-1.25E+2", comment="Tax & fee"))
    scoped.defined_names.add(DefinedName("Enabled", attr_text="TRUE"))
    caption_text = '"Jan, ""sales"""'
    scoped.active.defined_names.add(DefinedName("Caption", attr_text=caption_text, hidden=True))
    revenue_formula = "SUM(East!$A$1:$A$3)*2"
    selected_formula = 'IF(Enabled,"a,b","c")'
    scoped.defined_names.add(DefinedName("Revenue", attr_text=revenue_formula, comment="Net & fees"))
    scoped.active.defined_names.add(DefinedName("Selection", attr_text=selected_formula, hidden=True))
    scoped.active["D1"] = "=Selection"
    scoped["East"]["D1"] = "=Revenue"
    scoped.active["C1"] = "=Caption"
    scoped["East"]["C1"] = "=IF(Enabled,Amount,0)"
    scoped.save(str(csv_out) + ".names-input.xlsx")
    scoped.close()
    filtered = Workbook()
    data = filtered.active
    data.title = "Sales & Returns"
    for record in [("Dept", "USD"), ("Sales", 2), ("HR", 3), (None, 1), ("R&D", 4)]:
        data.append(record)
    data.row_dimensions[3].hidden = True
    data.auto_filter.ref = "A1:B5"
    data.auto_filter.add_filter_column(0, ["Sales", "R&D"], blank=True)
    data.auto_filter.filterColumn.append(FilterColumn(colId=1, customFilters=CustomFilters(
        _and=True,
        customFilter=[CustomFilter(operator="greaterThanOrEqual", val="01"), CustomFilter(operator="lessThan", val="4")],
    )))
    data.auto_filter.add_sort_condition("B2:B5", descending=True)
    data.auto_filter.sortState.caseSensitive = True
    data.auto_filter.sortState.sortCondition.append(SortCondition(
        ref="A2:A5", descending=False, customList="Sales,HR,R&D"))
    data.sheet_properties.filterMode = True
    dates = filtered.create_sheet("Calendar")
    for value in ["Date", datetime(2024, 2, 29, 8, 30, 5), "TBD", datetime(2025, 3, 1)]:
        dates.append([value])
    dates.row_dimensions[4].hidden = True
    dates.auto_filter.ref = "A1:A4"
    dates.auto_filter.filterColumn.append(FilterColumn(colId=0, filters=Filters(
        blank=True, calendarType="gregorian", filter=["TBD"],
        dateGroupItem=[DateGroupItem(year=2024, month=2, day=29, hour=8, minute=30, second=5, dateTimeGrouping="second")],
    )))
    filtered.save(str(csv_out) + ".filters-input.xlsx")
    filtered.close()
    staff = Workbook()
    roster = staff.active
    for record in [("Team", "Name"), ("Sales", "A"), ("HR", "B"), ("R&D", "C")]:
        roster.append(record)
    roster.row_dimensions[3].hidden = True
    selections = AutoFilter(ref="A1:B4")
    selections.add_filter_column(0, ["R&D", "Sales"], blank=True)
    selections.filterColumn[0].filters.dateGroupItem = [DateGroupItem(year=2024, month=2, dateTimeGrouping="month")]
    selections.filterColumn.append(FilterColumn(colId=1, customFilters=CustomFilters(
        _and=False, customFilter=[CustomFilter(val="A*"), CustomFilter(val="C*")],
    )))
    roster.add_table(Table(displayName="Staff", ref="A1:B4", autoFilter=selections,
                           tableColumns=[TableColumn(id=1, name="Team"), TableColumn(id=2, name="Name")]))
    staff.save(str(csv_out) + ".table-filter-input.xlsx")
    staff.close()
    pane_input = Workbook()
    pane_input.active.freeze_panes = "B3"
    pane_input.active.sheet_view.pane.state = "frozenSplit"
    pane_input.active.sheet_view.tabSelected = True
    pane_input.active.sheet_view.selection[-1].activeCell = "D5"
    pane_input.active.sheet_view.selection[-1].sqref = "D5"
    pane_input.save(str(csv_out) + ".pane-input.xlsx")
    pane_input.close()
    calculated = Workbook()
    body_formula = "Costs[[#This Row],[Units]]*5"
    calculated.active.append(["Units", "Amount"])
    calculated.active.append([2, "=" + body_formula])
    calculated.active.append([3, 17])
    costs = Table(displayName="Costs", ref="A1:B3", tableColumns=[
        TableColumn(id=1, name="Units"),
        TableColumn(id=2, name="Amount", calculatedColumnFormula=TableFormula(attr_text=body_formula, array=False)),
    ])
    calculated.active.add_table(costs)
    calculated.save(str(csv_out) + ".column-input.xlsx")
    calculated.close()
    accounting_ids = [5, 6, 7, 8, 41, 42, 43, 44]
    accounting = Workbook()
    for i, format_id in enumerate(accounting_ids, 1):
        accounting.active.cell(i, 1, -1234.56).number_format = BUILTIN_FORMATS[format_id]
    accounting.active["B1"].number_format = BUILTIN_FORMATS[5]
    accounting.save(str(csv_out) + ".accounting-input.xlsx")
    accounting.close()
    scientific = Workbook()
    scientific.active["A1"] = 45292.5
    scientific.active["A1"].number_format = "##0.0E+0"
    scientific.save(str(csv_out) + ".scientific-input.xlsx")
    scientific.close()
    clocks = Workbook()
    clocks.active.append([time(), time(12), time(12, 34, 56, 123000), 0.5])
    clocks.save(str(csv_out) + ".clock-input.xlsx")
    clocks.close()
    records = [["ID", "Note"], ["001", 'Ada, "李"'], ["002", "two\nlines"], ["003", "=text"]]
    with csv_in.open("w", newline="", encoding="utf-8-sig") as stream:
        csv.writer(stream).writerows(records)
        stream.write('004,  " preserved, inside "  \r\n')
    records.append(["004", " preserved, inside "])
    with Path(str(csv_in) + ".tsv").open("w", newline="", encoding="utf-8") as stream:
        csv.writer(stream, delimiter="\t", quotechar=None, quoting=csv.QUOTE_NONE).writerow(
            ['"李"', '{"formula":"6*7","result":42}']
        )
    with Path(str(csv_in) + ".wide").open("w", newline="", encoding="utf-16-le") as stream:
        csv.writer(stream).writerow(["\ufeff李", "😀, snow", 42])
    with Path(str(csv_in) + ".latin").open("w", newline="", encoding="latin-1") as stream:
        csv.writer(stream).writerow(["\x80", "café", 3])
    with Path(str(csv_in) + ".settings").open("w", newline="", encoding="utf-8") as stream:
        csv.writer(stream).writerows([[" 李 ", " café "], [], [" next ", " last "]])
    with Path(str(csv_in) + ".blanks").open("w", newline="", encoding="utf-8") as stream:
        stream.write("1,first\r\n   \r\n\r\n  ,next\r\n7,last\r\n  ")
    with Path(str(csv_in) + ".dates").open("w", newline="", encoding="utf-8") as stream:
        csv.writer(stream).writerow(["02-29", "13:14", "05 day", "April", "02-30", "09", "2024-07-10 June", "2024-07-10 July",
                                     "Wed 10 Jul 2024", "Wed, 10 Jul 2024", "10 July 2024 Wednesday",
                                     "2024 Q", "2024 X", "2024-07-10 15:24:17.SS", "2024-07-10 15:24:17.123",
                                     "true", "false", "#N/A", "#REF!", "123"])
    # Reproduce the empty extension marker emitted by ExcelJS on a standard
    # bar generated independently of either JavaScript writer.
    bars = Workbook()
    bars.active.conditional_formatting.add("A1:A10", DataBarRule(
        start_type="num", start_value=0, end_type="num", end_value=80, color="FF00DD66",
    ))
    original = BytesIO()
    bars.save(original)
    bars.close()
    marker = (
        b'<extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" '
        b'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">'
        b'<x14:id/></ext></extLst>'
    )
    with ZipFile(original) as source_zip, ZipFile(str(incoming) + ".bar.xlsx", "w") as bar_zip:
        for entry in source_zip.infolist():
            data = source_zip.read(entry)
            if entry.filename == "xl/worksheets/sheet1.xml":
                assert data.count(b"</dataBar>") == 1
                data = data.replace(b"</dataBar>", b"</dataBar>" + marker)
            bar_zip.writestr(entry, data)
    source = Workbook()
    source.properties.title = "From openpyxl"
    source.properties.language = "th-TH"
    source.properties.revision = "42"
    source.properties.contentStatus = "Waiting & reviewed"
    source.create_sheet("Archive").sheet_state = "hidden"
    source.active.append(["inline 李", False, datetime(2024, 2, 29, 12, 34, 56), "=1+1"])
    source.active.freeze_panes = "B2"
    source.active.auto_filter.ref = "A1:D2"
    source.active.print_area = "A1:D12"
    source.active.print_title_rows = "1:2"
    source.active.print_title_cols = "A:B"
    source.active.page_setup.orientation = "landscape"
    source.active.page_setup.paperSize = "9"
    source.active.oddHeader.center.text = "Orders"
    source.active.sheet_view.zoomScale = 130
    source.active["A2"] = "Example"
    source.active["A2"].hyperlink = "https://example.org"
    linked_values = (("P2", 0), ("Q2", False), ("R2", 12.5), ("S2", True),
                     ("W2", datetime(2024, 4, 18, 12)), ("U2", "#REF!"),
                     ("V2", CellRichText(TextBlock(InlineFont(b=True), "See & "), "read")))
    for address, value in linked_values:
        source.active[address] = value
        source.active[address].hyperlink = Hyperlink(ref=address, target="https://example.org/" + address,
                                                   tooltip="Label " + address)
    blank_source = source.active["X2"]
    blank_source.hyperlink = Hyperlink(ref="X2", target="https://example.org/blank", tooltip="Blank")
    blank_source.value = None
    blank_source.number_format = "0.00"
    source.active["C2"] = "Archive"
    source.active["C2"].hyperlink = Hyperlink(ref="C2", location="'Archive'!A1")
    source.active["D2"] = "Items"
    source.active["D2"].hyperlink = Hyperlink(ref="D2", location="Items")
    source.active["E2"] = "Archived price"
    source.active["E2"].hyperlink = Hyperlink(ref="E2", location="'Archive'!Item.Price")
    source.active["F2"] = "Columns"
    source.active["F2"].hyperlink = Hyperlink(ref="F2", location="'Archive'!$C:$E")
    source.active["G2"] = "Rows"
    source.active["G2"].hyperlink = Hyperlink(ref="G2", location="1:3")
    rule = DataValidation(type="list", formula1='"Yes,No"', allow_blank=True)
    rule.add("D5:D10")
    rule.add("K5:M6")
    rule.add("O7")
    hint = DataValidation(showInputMessage=True, promptTitle="Hint", prompt="A & B")
    hint.add("F5:F10")
    source.active.add_data_validation(hint)
    source.active.add_data_validation(rule)
    source.defined_names.add(DefinedName("Items", attr_text="'Sheet'!$A$1:$B$3"))
    archive = source["Archive"]
    archive.append(["Name", "Units"])
    archive.append(["Pens", 2])
    table = Table(displayName="ArchiveList", ref="A1:B2")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleLight2", showRowStripes=True)
    archive.add_table(table)
    source.defined_names.add(DefinedName("ArchivedUnits", attr_text="SUM(ArchiveList[[#Data],[Units]])"))
    source.active["B2"].comment = Comment("From Python", "Sample Author")
    family_ns = 'http://schemas.microsoft.com/office/thememl/2012/main'
    family_uri = '{05A4C25C-085E-4340-85A3-A5531E510DB2}'
    family_id = '{DEADBEEF-AAAA-BBBB-CCCC-0123456789AB}'
    variant_id = '{CAFEBABE-1111-2222-3333-ABCDEF012345}'
    family_xml = (
        f'<a:extLst><a:ext uri="{family_uri}">'
        f'<t:themeFamily xmlns:t="{family_ns}" name="River &amp; Sky" id="{family_id}" vid="{variant_id}"/>'
        '</a:ext><a:ext uri="other"><extra xmlns="urn:test"/></a:ext></a:extLst>'
    )
    source.loaded_theme = theme_xml.replace("4F81BD", "EA0234").replace(
        "</a:theme>", family_xml + "</a:theme>"
    ).encode("utf-8")
    source.active.sheet_format.defaultRowHeight = 16.5
    source.active.sheet_format.defaultColWidth = 12.25
    range_links = Workbook()
    range_links.active["A1"] = "Read"
    range_links.active["A1"].hyperlink = "https://example.org/report"
    range_links.active["A1"].hyperlink.ref = "A1:B2"
    link_file = str(incoming) + ".links.xlsx"
    range_links.save(link_file)
    with ZipFile(link_file) as archive:
        Path(link_file + ".rels").write_bytes(archive.read("xl/worksheets/_rels/sheet1.xml.rels"))
        Path(link_file + ".styles").write_bytes(archive.read("xl/styles.xml"))
    assert load_workbook(link_file).active["B2"].hyperlink.target == "https://example.org/report"
    source.save(incoming)
    source.close()
    with ZipFile(incoming) as archive_xml:
        Path(str(incoming) + ".xml").write_bytes(archive_xml.read("xl/worksheets/sheet1.xml"))
    run(
        [
            "node",
            "--input-type=module",
            "-e",
            """
            import { Workbook, PaperSize, stream } from 'excelts';
            import { mock } from 'node:test';
            mock.timers.enable({apis:['Date'], now:new Date(2024, 6, 13, 12, 34, 57)});
            const streaming = new stream.xlsx.WorkbookWriter({filename:process.argv[1]+'.stream.xlsx',zip:{forceZip64:true,forceLocalTime:true,comment:'Report 梅',zlib:{level:3,strategy:1,memLevel:5,windowBits:13,chunkSize:2048,flush:2,finishFlush:4}},useStyles:true,creator:'Reporter',created:new Date('2024-03-21T01:02:03Z'),lastPrinted:new Date('2024-04-01T02:03:04Z')});
            streaming.zip.pipe(createWriteStream(process.argv[1]+'.archive.xlsx'));
            const startup=await streaming.promise;
            if(startup.length!==2||startup.some(value=>value!==undefined))throw new Error('Writer startup failed');
            if(streaming.zipOptions.zlib.level!==3||streaming.zipOptions.comment!=='Report 梅')throw new Error('ZIP settings mismatch');
            const streamed = streaming.addWorksheet('Large', {
              tabColor:{argb:'FF336699'}, autoFilter:'A1:B3001', useSharedStrings:false,
              properties: { outlineLevelCol: 1 },
              pageSetup: {fitToPage:true, fitToWidth:7, fitToHeight:5},
              headerFooter: {firstHeader:'&CHello Exceljs', firstFooter:'&CHello World'},
            });
            streamed.stream.pipe(createWriteStream(process.argv[1]+'.sheet.xml',{highWaterMark:1}));
            streamed.properties.tabColor.argb='FF0000FF';
            streamed.properties.outlineLevelCol=2;
            streamed.properties.defaultRowHeight=31;
            const emptyStylePart=streaming.styles.xml;
            if(emptyStylePart!==streaming.styles.toXml())throw new Error('Inconsistent style snapshot');
            const numberId=streaming.styles.addStyleModel({numFmt:'0.00'});
            if(emptyStylePart===streaming.styles.xml)throw new Error('Stale style snapshot');
            if(numberId!==1||streaming.styles.addDxfStyle({font:{italic:true}})!==0)throw new Error('Unexpected style IDs');
            streamed.addConditionalFormatting({ref:'B2:B3001',rules:[{type:'expression',formulae:['B2>100'],style:{font:{bold:true}}}]});
            const countColumn=streamed.getColumn(2);
            countColumn.width=12;
            countColumn.numFmt='0.00';
            countColumn.outlineLevel=1;
            streamed.addRow(['Name','Count']).commit();
            countColumn.width=24;
            countColumn.hidden=true;
            countColumn.outlineLevel=2;
            countColumn.numFmt='0.000';
            for(let i=2;i<=3000;i++){
              const row=streamed.addRow(['User '+i,i]);
              if(i>2)row.getCell(2).numFmt='0.00';
              if(i===3)row.getCell(1).note={texts:[{text:'Row note'}],anchor:'1, 34, 2, 9, 4, 51, 8, 4'};
              if(i===10)row.addPageBreak(1,2);
              row.commit();
            }
            const splitRow = Buffer.from('<row r="3001"><c r="A3001" t="inlineStr"><is><t>A &amp; 李</t></is></c><c r="B3001"><v>3001</v></c></row>');
            const splitEntity = splitRow.indexOf('&amp;') + 2;
            const splitChar = splitRow.indexOf('李') + 1;
            streamed.stream.uncork();
            const ForeignBytes=(await import('node:vm')).runInNewContext('Uint8Array');
            const stagedFragment=new ForeignBytes(splitRow.length+8).fill(255);
            stagedFragment.set(splitRow,4);
            await streamed.stream.write(stagedFragment.subarray(4,4+splitEntity));
            await streamed.stream.write(splitRow.subarray(splitEntity,splitChar).toString('base64'),'base64');
            const closed = new Promise(resolve=>streamed.stream.once('close', resolve));
            streamed.stream.destroy();
            await closed;
            const preview=streamed.stream.toBuffer();
            if(!preview.equals(splitRow.subarray(0,splitChar)))throw new Error('Missing split row bytes');
            preview.fill(0);
            await streamed.stream.write(splitRow.subarray(splitChar).toString('hex'),'hex');
            const capturedHeader = {firstHeader:'&CInitial',firstFooter:'&CInitial'};
            streamed.headerFooter=capturedHeader;
            capturedHeader.firstHeader='&CHello Exceljs';
            capturedHeader.firstFooter='&CHello World';
            const assignedPage = {orientation:'portrait', fitToWidth:1, fitToHeight:5,
              margins:{left:0.7,right:0.7,top:0.75,bottom:0.75,header:0.3,footer:0.3}};
            streamed.pageSetup = assignedPage;
            assignedPage.fitToWidth = 7;
            assignedPage.orientation = 'landscape';
            assignedPage.margins.left = 0.9;
            streamed.dataValidations.add('B2',{type:'whole',operator:'greaterThan',formulae:[1]});
            await streamed.protect('',{selectLockedCells:false});
            if(!streamed.stream.toBuffer().equals(splitRow))throw new Error('Snapshot changed row bytes');
            const observedPrefix=streamed.stream.read(7);
            const observedMiddle=streamed.stream.read(7);
            const observedTail=streamed.stream.read();
            if(!Buffer.concat([observedPrefix,observedMiddle,observedTail]).equals(splitRow))throw new Error('Worksheet read lost bytes');
            if(streamed.stream.toBuffer()!==null)throw new Error('Retained consumed bytes');
            streamed.commit();
            let deniedDestroy = false;
            try { streamed.destroy(); } catch(error) {
              if(error.message!=='Invalid Operation: destroy') throw error;
              deniedDestroy = true;
            }
            if(!deniedDestroy || streaming.getWorksheet(streamed.id)!==streamed)throw new Error('Lost streaming worksheet');
            if(streamed.stream.toBuffer()!==null)throw new Error('Retained worksheet snapshot');
            streamed.unprotect();
            streamed.autoFilter='A1:C10';
            streamed.rowBreaks.length=0;
            streamed.dataValidations.remove('B2');
            assignedPage.fitToWidth = 2;
            assignedPage.orientation = 'portrait';
            assignedPage.margins.left = 1.2;
            assignedPage.printArea = 'A1:B3001';
            capturedHeader.firstHeader='&CToo late';
            streamed.headerFooter.firstFooter='&CToo late';
            if (streamed.conditionalFormatting[0].rules[0].priority!==1) throw new Error('Missing rule priority');
            streamed.removeConditionalFormatting();
            const replacement = new Workbook();
            replacement.addWorksheet('Discarded').addRow(['Discarded']);
            streaming.model = replacement.model;
            const foreignTabs=replacement.worksheets;
            streaming.worksheets=foreignTabs;
            streaming.useSharedStrings=true;
            const labels=streaming.addWorksheet('Labels');
            labels.addRow(['Region','Region']).commit();
            labels.addRow(['unique']);
            labels.useSharedStrings=false;
            await labels.stream.write('<row r="3"><c r="A3" t="s"><v>0</v></c><c r="B3" s="'+numberId+'"><v>4.5</v></c></row>');
            await streaming.commit();
            if(streaming.styles.xml!==streaming.styles.toXml())throw new Error('Final style snapshot mismatch');
            const styleParts=[];
            streaming.styles.render({writeXml:xml=>styleParts.push(xml)});
            if(styleParts.length!==1)throw new Error('Expected one style snapshot');
            await writeFile(process.argv[1]+'.styles.xml',styleParts[0]);
            const cachedReader=new stream.xlsx.WorkbookReader(process.argv[1]+'.stream.xlsx',{styles:'cache',worksheets:'ignore'});
            cachedReader.worksheets=foreignTabs;
            await cachedReader.read();
            if(streaming.worksheets!==foreignTabs || cachedReader.worksheets!==foreignTabs)
              throw new Error('Streaming worksheet assignment lost');
            const descriptors=cachedReader.model.sheets;
            if(descriptors.length!==2 || descriptors[0].name!=='Large' || descriptors[1].name!=='Labels' ||
              descriptors[1].rId!==labels.rId)throw new Error('Streaming workbook metadata');
            const extra=cachedReader.styles.addDxfStyle({font:{underline:true},numFmt:'0.0000000'});
            if(extra!==2)throw new Error('Unexpected cached differential ID');
            await writeFile(process.argv[1]+'.appended.xml',cachedReader.styles.xml);
            const strings=streaming.sharedStrings;
            if(strings.count!==1||strings.totalRefs!==2||strings.values[0]!=='Region')throw new Error('Unexpected labels');
            const refs=streaming.commentRefs;
            if(refs.length!==1||refs[0].commentName!=='comments1'||refs[0].vmlDrawing!=='vmlDrawing1')throw new Error('Unexpected comment parts');
            if(streamed.rId!=='rId4'||labels.rId!=='rId5')throw new Error('Wrong relationship IDs');
            mock.timers.reset();
            import { createWriteStream, createReadStream } from 'node:fs';
            const styleOwner = new stream.xlsx.WorkbookReader(process.argv[4],{styles:'cache',worksheets:'ignore'});
            await styleOwner.read();
            const styledSheet = new stream.xlsx.WorksheetReader({
              workbook:styleOwner,id:1,options:{worksheets:'emit',styles:'ignore'},
              iterator:createReadStream(process.argv[4]+'.xml')
            });
            const sheetDates=[];
            styledSheet.on('row',row=>{if(row.number===1) sheetDates.push(row.getCell(3).value);});
            await styledSheet.read();
            if(sheetDates.length!==1||sheetDates[0].toISOString()!=='2024-02-29T12:34:56.000Z')
              throw new Error('Incorrect standalone worksheet date');
            const linkedBook = new stream.xlsx.WorkbookReader(process.argv[4]+'.links.xlsx',{hyperlinks:'emit',styles:'cache'});
            const ranges = [], destinations = [];
            linkedBook.on('worksheet', sheet=>sheet.on('hyperlink',link=>ranges.push(link)));
            let linkHandle;
            linkedBook.on('hyperlinks', links=>{
              linkHandle=links;
              links.each(link=>destinations.push(link));
            });
            await linkedBook.read();
            const linkStyles=await (await import('node:fs/promises')).readFile(process.argv[4]+'.links.xlsx.styles','utf8');
            if(linkedBook.styles.toXml()!==linkStyles)throw new Error('Lost original style XML');
            const linkChunks=[];
            for await(const chunk of linkHandle.iterator)linkChunks.push(chunk);
            const linkXml=await (await import('node:fs/promises')).readFile(process.argv[4]+'.links.xlsx.rels');
            if(linkHandle.workbook!==linkedBook || linkHandle.options!==linkedBook.options ||
                !Buffer.concat(linkChunks).equals(linkXml))throw new Error('Incorrect relationship handle');
            if(ranges.length!==1 || ranges[0].ref!=='A1:B2' || destinations.length!==1 ||
                ranges[0].rId!==destinations[0].rId || destinations[0].target!=='https://example.org/report')
              throw new Error('Lost hyperlink range');
            const selectedLinks = new stream.xlsx.WorksheetReader({
              workbook: new Workbook(), id:1, options:{worksheets:'ignore',hyperlinks:'cache'},
              iterator:createReadStream(process.argv[4]+'.xml',{encoding:'utf8',highWaterMark:41})
            });
            selectedLinks.on('row', () => {throw new Error('Unexpected row in hyperlink scan');});
            await selectedLinks.read();
            const directLinks = selectedLinks.hyperlinks;
            if (Object.keys(directLinks).length !== 14 || directLinks.A2.rId !== 'rId1' ||
                directLinks.C2.location !== "'Archive'!A1" || directLinks.D2.location !== 'Items' ||
                directLinks.E2.location !== "'Archive'!Item.Price" || directLinks.F2.location !== "'Archive'!$C:$E" ||
                directLinks.G2.location !== '1:3') throw new Error('Wrong standalone worksheet links');

            import { writeFile } from 'node:fs/promises';
            import { finished } from 'node:stream/promises';
            import { Stream } from 'node:stream';
            import { writeRows } from './test/writer-examples.mjs';
            const selectedFileStream=createWriteStream(process.argv[4]+'.selected.xlsx');
            const selectedWriter=new stream.xlsx.WorkbookWriter({
              stream:selectedFileStream,get filename(){throw new Error('Unexpected filename lookup');}
            });
            selectedWriter.addWorksheet('Original').addRow([17]).commit();
            await Promise.all([selectedWriter.commit(),finished(selectedFileStream)]);
            const buffered = new stream.xlsx.WorkbookWriter({useStyles:true,useSharedStrings:true,filename:''});
            writeRows(buffered);
            const implicitStream = buffered.addWorksheet('Implicit styles');
            implicitStream.getCell('B2').value='label';
            implicitStream.getCell('B2').font={italic:true};
            implicitStream.mergeCells('B2:D4');
            implicitStream.getRow(2).commit();
            const destination = createWriteStream(process.argv[7]+'.piped.xlsx');
            buffered.stream.pipe(destination);
            await Promise.all([buffered.commit(),finished(destination)]);
            const observed = new stream.xlsx.WorkbookWriter();
            observed.addWorksheet('Observed').addRow(['Report',7]).commit();
            observed.stream.setEncoding('hex');
            observed.stream.cork();
            observed.stream.pause();
            const observedChunks = [];
            observed.stream.on('readable',()=>observedChunks.push(observed.stream.read(0)));
            await observed.commit();
            const observedFile = createWriteStream(process.argv[7]+'.observed.xlsx');
            observedFile.end(Buffer.concat(observedChunks));
            await finished(observedFile);
            import { datedReport, report, editedReport } from './test/fixture.mjs';
            import { orderReport } from './examples/report.mjs';
            const componentSource=new Workbook();
            const componentRow=componentSource.addWorksheet('Styles').addRow([2,3]);
            for(const n of [1,2]){
              componentRow.getCell(n).style={font:{size:12},border:{top:{style:'thin'}},fill:{type:'pattern',pattern:'solid',fgColor:{argb:'FF112233'}},numFmt:n===1?'0%':'0.0'};
            }
            const componentCopy=await new Workbook().xlsx.load(await componentSource.xlsx.writeBuffer());
            const editedComponent=componentCopy.getWorksheet().getCell('A1');
            editedComponent.font.size=17;
            editedComponent.border.top.style='double';
            editedComponent.fill.fgColor.argb='FF778899';
            await componentCopy.xlsx.writeFile(process.argv[7]+'.components.xlsx');
            const windows = new Workbook();
            windows.views = [{activeTab: 0}, {visibility:'hidden'}, {visibility:'veryHidden'}];
            windows.properties = {date1904:true};
            windows.calcProperties.fullCalcOnLoad = true;
            const windowSheet = windows.addWorksheet('Window', {
              properties: {tabColor: {argb: 'FFFF0000'}},
              views: [{state: 'frozen', xSplit: 1, ySplit: 1, showGridLines: false}],
              pageSetup: {
                paperSize: PaperSize.A3, orientation: 'landscape',
                printArea: 'G10:A1&&A20:G11', printTitlesRow: '1:3', printTitlesColumn: 'A:C',
              },
              headerFooter: {
                oddHeader: '&C&KCCCCCC&"Aril"52 exceljs', oddFooter: '&Lexceljs&C&F&RPage &P',
                differentFirst:true, firstHeader:'&CHello Exceljs', differentOddEven:true, evenFooter:'&C&A',
              },
            });
            const oldName=windows.definedNames.getMatrix('Separate');
            windows.definedNames.model=[
              {name:'Empty',ranges:[]},
              {name:'Earlier',ranges:[]},
              {name:'Later',ranges:[]},
              {name:'Separate',ranges:['Window!$A$1']},
              {name:'Separate',ranges:['Window!$D$5']},
            ];
            oldName.addCell('Window!H8');
            windows.definedNames.getMatrix('Earlier');
            windows.definedNames.add('Window!A1','Later');
            windows.definedNames.add('Window!A1','Earlier');
            windows.definedNames.add('Window!$D$4:$A$1','Punctured');
            windows.definedNames.remove('Window!B2','Punctured');
            const windowProperties = {...windowSheet.properties,tabColor:{argb:'FF0000FF'}};
            windowSheet.properties=windowProperties;
            windowProperties.tabColor.argb='FFFF0000';
            windowProperties.defaultRowHeight=22;
            windowSheet.getCell('A1').value = new Date('2024-01-01T00:00:00Z');
            const frozen = windows.addWorksheet('Frozen',{autoFilter:{from:{row:3,column:1},to:{row:5,column:12}}});
            frozen.views = [{state:'frozen', xSplit:2, ySplit:1, topLeftCell:'G10', activeCell:'A1'}];
            frozen.views[0].ySplit = 3;
            frozen.views[0].tabSelected = true;
            frozen.views[0].zoomScale = 123;
            const split = windows.addWorksheet('Split');
            split.views = [{state:'split', xSplit:2000, ySplit:3000, topLeftCell:'G10', activeCell:'A1'}];
            split.views[0].showGridLines = false;
            split.views[0].activePane = 'topRight';
            split.autoFilter = {from:'D7',to:{row:3,column:5}};
            split.getCell('A2').value={text:'Filter',hyperlink:'#Split!H7:D3'};
            split.autoFilter.to.column = 8;
            split.orderNo=1.5;
            split.pageSetup.printArea='C1:H8';
            split.getCell('D3').name='FilterStart';
            for (const name of ['Cut', 'Insert']) {
              const columns = windows.addWorksheet(name);
              columns.columns = [
                {header:'Id',key:'id',width:10},
                {header:'Name',key:'name',width:32},
                {header:['Date of Birth','A.K.A. D.O.B.'],key:'dob',width:15,hidden:true},
              ];
              columns.getColumn(5).outlineLevel = 1;
              columns.getColumn(6).values = [1,2,3,4,5];
              columns.getColumn(7).values = [,,2,3,,5,,7,,,,11];
              columns.getCell('G11').note = 'Prime';
              columns.spliceColumns(3,2);
              if (name === 'Insert') columns.spliceColumns(3,1,[1,2,3,4,5],['one','two','three','four','five']);
            }
            const columnDefs = windows.addWorksheet('Column definitions');
            const amountStyle = {font:{bold:true},numFmt:'0.0'};
            columnDefs.getColumn(1).defn={header:'Amount',key:'amount',width:14,style:amountStyle};
            amountStyle.font.italic=true;
            amountStyle.numFmt='0.00';
            const resetColumn=columnDefs.getColumn(2);
            resetColumn.defn={key:'retained',header:'Retained',hidden:true,style:{numFmt:'0.0'}};
            resetColumn.defn=null;
            columnDefs.addRow({amount:2,retained:3});
            const rowsSheet = windows.addWorksheet('Rows');
            rowsSheet.columns = [{key:'id'},{key:'name',style:{numFmt:'0.00'}},{key:'dob'}];
            rowsSheet.setColumnKey('2',rowsSheet.getColumn(1));
            const sourceRow = rowsSheet.addRow([1,,,4]);
            sourceRow.height = 19;
            sourceRow.font = {bold:true};
            const results = rowsSheet.addRows([,[2,3],,{id:3,2:99,name:4,dob:new Date('2024-02-29T12:00:00Z')}], 'i+');
            results[1].addPageBreak();
            const inheritedTitle = windows.addWorksheet('Inherited title');
            inheritedTitle.getRow(1).font = {bold:true};
            inheritedTitle.getColumn(2).numFmt='0.000';
            const heldBlank=inheritedTitle.getCell('B1');
            inheritedTitle.mergeCells('A1:B1');
            heldBlank.value='Heading';
            inheritedTitle.getCell('B2').numFmt='General';
            inheritedTitle.getCell('B2').value=5;
            const titles = windows.addWorksheet('Titles');
            titles.getCell('B1').font = {italic:true};
            titles.mergeCells('B1:D2');
            titles.addRow([1,2,3,4], 'i');
            const rangeLookup = windows.addWorksheet('Range lookup');
            rangeLookup.getCell('A1:XFD1048576').value='start';
            rangeLookup.getCell('$D$4:B2').value='reversed';
            const released = windows.addWorksheet('Released cells');
            released.getCell('G1').value='unmerged';
            released.mergeCells('G1:J2');
            released.unMergeCells('H2');
            if (released.columnCount !== 10 || released.findRow(2).cellCount !== 10)
              throw Error('Unmerge positions');
            const cells = windows.addWorksheet('Cell styles');
            cells.getCell('C3').value=new Date('1968-06-01T00:00:00Z');
            cells.mergeCells('A4:B5');
            cells.getCell('B5').value='Hello, World!';
            cells.getCell('B5').style.font={name:'Arial',size:12};
            cells.unMergeCells('A4');
            cells.getCell('B5').value='Separate';
            cells.getCell('B5').style.font={italic:true};
            const common={font:{name:'Arial',size:11},numFmt:'0.0'};
            for(const address of ['F2','G2']){
              cells.getCell(address).value=4;
              cells.getCell(address).style=common;
            }
            common.font.size=20;
            cells.getCell('F2').numFmt='0.000';
            cells.mergeCells(10,11,12,13);
            cells.findCell('M12').value='Group';
            cells.findRows(10,3)[2].findCell(13).style.font={bold:true};
            for(const name of ['Active styles','Cleared styles']){
              const formatted=windows.addWorksheet(name);
              formatted.getColumn(3).numFmt='0.00';
              formatted.getRow(4).font={bold:true};
              formatted.getCell('B2').value='label';
              formatted.getCell('B2').font={italic:true};
              formatted.mergeCells('B2:D4');
              if(name==='Cleared styles') formatted.unMergeCells('C3');
              else {
                formatted.model=formatted.model;
                formatted.getRow(3).font={italic:true,bold:true};
                formatted.getColumn(2).numFmt='0.000';
              }
            }
            const dateTab=windows.addWorksheet('Merged date');
            dateTab.getCell('B2').value=new Date('2024-02-03T00:00:00Z');
            dateTab.mergeCells('B2:D4');
            dateTab.getCell('C3');
            const standalone=windows.addWorksheet('Standalone row');
            standalone.getRow(10).model=cells.getRow(10).model;
            if(standalone.getRow(10).cellCount!==11) throw Error('Copied an active follower');
            standalone.getRow(2).model=released.getRow(2).model;
            standalone.findCell('J2').value='cleared';
            for(const [name,mode] of [['Previous','i+'],['Original','o+']]) {
              const sheet=windows.addWorksheet(name);
              sheet.getColumn(2).numFmt='0.00';
              for(let n=1;n<=3;n++) {
                const source=sheet.addRow([n,,,n]);
                source.height=18+n;
                source.font={name:'Source'+n};
              }
              sheet.insertRows(2,[[4,5],[6,7]],mode);
            }
            const heights=windows.addWorksheet('Heights');
            for (const height of [11,22,33,44]) heights.addRow([height]).height=height;
            heights.insertRows(2, [['first'], ['second']]);
            heights.spliceRows(4,2,['replacement']);
            const dependent=windows.addWorksheet('Dependent');
            dependent.fillFormula('B2:B5','B1+1',(row,col)=>(dependent.getCell(row-1,col).result??0)+1);
            dependent.fillFormula('F3:E2','D1+1',[[1],[3,4]]);
            const headed=windows.addWorksheet('Live headers');
            const headerLines=['Original','Second'];
            headed.columns=[{header:headerLines},{header:headerLines}];
            headerLines[0]='Revised';
            headed.getColumn(1).headers.push('Third');
            headed.getColumn(2).header=headerLines;
            const cleared=windows.addWorksheet('Column blanks');
            const amounts=cleared.getColumn(1);
            amounts.values=['remove','keep','old'];
            cleared.getCell('A1').font={bold:true};
            cleared.getCell('A1').note='retained';
            amounts.values=[undefined,,'new',undefined];
            const spliced=windows.addWorksheet('Spliced');
            spliced.addRows([[1],[2],[3],[4],[5],[6],[7]]);
            spliced.spliceRows(4,3);
            spliced.spliceRows(3,1,[1,2,3,4,5],['one','two','three','four','five']);
            spliced.getRow(3).splice(3,2);
            spliced.getRow(3).splice(4,1,'new value 1','new value 2');
            import { validationExamples } from './test/validation-examples.mjs';
            const validated = windows.addWorksheet('Rules');
            const named = validated.getCell('A1');
            named.name = 'PI';
            named.names = ['thing1','thing2'];
            named.removeName('thing1');
            const plain = windows.definedNames.getMatrix('Plain');
            plain.findRowCell([],{sheetName:'Rules',row:'2',col:'3',address:'C2',$col$row:'$C$2'},true);
            windows.definedNames.add('Rules!B2:D5', 'FillCheck');
            const fillGrid = windows.definedNames.getMatrix('FillCheck').sheets.Rules;
            fillGrid[2].fill(undefined);
            fillGrid.fill(undefined, -2);
            fillGrid[3].fill(undefined, 3, 4);
            const copied = windows.definedNames.getMatrix('CopyPoints');
            for(const address of ['A1','D1','D4']) copied.addCell('Rules!'+address);
            const copyGrid = copied.sheets.Rules;
            copyGrid.copyWithin(-1,0,1);
            copyGrid[1].copyWithin(1,2,3);
            const front = windows.definedNames.getMatrix('FrontEdit');
            front.addCell('Rules!C4');
            const frontRows = front.sheets.Rules;
            frontRows.shift();
            frontRows[3].shift();
            frontRows.unshift(undefined,[,{sheetName:'Rules',row:1,col:1}]);
            const reversedGrid = windows.definedNames.getMatrix('Reversed');
            reversedGrid.addCell('Rules!C3');
            const reversible = reversedGrid.sheets.Rules;
            reversible.length=7;
            reversible[1]=new Array(4);
            reversible[3].length=7;
            reversible.reverse()[3].reverse();
            const appended = windows.definedNames.getMatrix('Appended').findSheet({sheetName:'Rules'},true);
            appended.push(undefined, [undefined,undefined,{sheetName:'Rules',row:1,col:2}], []);
            appended[2].push(undefined, {sheetName:'Rules',row:2,col:1});
            const gridName = windows.definedNames.getMatrix('Selection');
            const point = {sheetName:'Rules',row:4,col:3};
            gridName.findSheet(point,true);
            const view = windows.definedNames.matrixMap.Selection.sheets.Rules;
            const memberRow = gridName.findSheetRow(view,point,true);
            gridName.template={details:{label:'internal-only'}};
            gridName.findRowCell(memberRow,point,true);
            if(memberRow[3].details.label!=='internal-only')throw new Error('Missing point template');
            memberRow[4] = {sheetName:'Rules',row:4,col:4,address:'D4',$col$row:'$D$4'};
            delete memberRow[3];
            gridName.addCell('Rules!F4');
            memberRow.length = 5;
            gridName.addCell('Rules!A6:C9');
            delete view[6];
            const replacedRows = view.splice(6,2,[],[undefined,{sheetName:'Rules',row:7,col:1,address:'A7'}]);
            if (0 in replacedRows || replacedRows[1][3].address !== 'C7')
              throw new Error('Incorrect removed name row');
            view.length = 8;
            gridName.addCell('Rules!C8');
            const popped = view.pop();
            if(popped[3].address!=='C8' || view.length!==8) throw new Error('Missing removed address');
            const shiftName = windows.definedNames.getMatrix('Shifted');
            for(const cell of ['B2','D4','F4','C6']) shiftName.addCell('Rules!'+cell);
            const removedNameRows = shiftName.sheets.Rules.splice(4,1);
            const sidewaysName = windows.definedNames.getMatrix('Sideways');
            for(const cell of ['B2','D2','F2','B4']) sidewaysName.addCell('Rules!'+cell);
            sidewaysName.sheets.Rules[2].splice(4,1);
            if (removedNameRows[0][6].address !== 'F4') throw new Error('Missing removedNameRows name');
            gridName.addCell('Rules!D8');
            gridName.addCell('Rules!F10');
            const cut = view.splice(-3);
            if (cut[0][4].address !== 'D8' || 1 in cut || cut[2][6].address !== 'F10')
              throw new Error('Incorrect sparse row removal');
            validationExamples(new Date('2016-01-01Z')).forEach((rule, i) => {
              validated.getCell(i + 1, 1).dataValidation = rule;
            });
            import { addExampleNotes } from './test/note-examples.mjs';
            const notes = windows.addWorksheet('Notes');
            addExampleNotes(notes);
            notes.getCell('C1').value='Keep';
            notes.getCell('C1').note={editAs:'oneCells'};
            notes.getCell('D1').note={texts:[]};
            const insetBook = new Workbook();
            const insetCell = insetBook.addWorksheet('Auto').getCell('A1');
            insetCell.value=42;
            insetCell.note={texts:[{text:'Review'}],margins:{inset:[0.21,0.32,0.43,0.54]}};
            const boxedNote=insetBook.getWorksheet(1).getCell('B1');
            boxedNote.value=43;
            boxedNote.note={texts:[{text:'One'},{text:'Two'}],margins:{insetmode:'custom',inset:[0.1,0.2,0.3,0.4].map(n=>new Number(n))}};
            const reopenedInset = await new Workbook().xlsx.load(await insetBook.xlsx.writeBuffer());
            await reopenedInset.xlsx.writeFile(process.argv[4]+'.inset.xlsx');
            const sharedNote = {
              texts:[{text:'Before',font:{color:{argb:'FF112233'}}}],
              margins:{insetmode:'custom',inset:[0.1,0.2,0.3,0.4]},
              protection:{locked:'True',lockText:'True'}
            };
            notes.getCell('A2').note=sharedNote;
            notes.getCell('B2').note=sharedNote;
            notes.getCell('A2').note.texts[0].text='After';
            notes.getCell('B2').note.texts.push({text:' edits'});
            sharedNote.texts[0].font.color.argb='FF118855';
            sharedNote.margins.inset[1]=0.8;
            sharedNote.protection.locked='False';
            sharedNote.anchor='1, 34, 2, 9, 4, 51, 8, 4';
            import { exampleTable, changeColumn, totalsTable } from './test/table-examples.mjs';
            windows.addWorksheet('Table totals').addTable(totalsTable());
            const intersections = windows.addWorksheet('Column defaults');
            const populated = intersections.addRow(['Title']);
            populated.font={bold:true};
            populated.numFmt='0.0';
            intersections.getColumn(3).font={italic:true};
            intersections.getColumn(3).numFmt='0.00';
            const leadingTotals = windows.addWorksheet('Leading totals').addTable({
              name:'Leading',ref:'A1',totalsRow:true,
              columns:[{name:'Item'},{name:'Amount',totalsRowFunction:'sum',totalsRowResult:12}],
              rows:[['A',12]],
            });
            leadingTotals.addColumn({name:'Region'},['West'],0);
            leadingTotals.commit();
            const delayed = windows.addWorksheet('Delayed totals').addTable({
              name:'Delayed',ref:'A1',columns:[{name:'Label'},{name:'Qty',totalsRowResult:0},{name:'Price',totalsRowResult:12}],rows:[['pen',0,12]],
            });
            delayed.totalsRow=true;
            delayed.getColumn(1).totalsRowFunction='sum';
            delayed.getColumn(2).totalsRowFunction='max';
            delayed.commit();
            const tabular = windows.addWorksheet('Table examples');
            const reportTable = tabular.addTable(exampleTable());
            tabular.getColumn('E').numFmt = '0.00';
            tabular.getCell('E5').alignment = {horizontal:'right'};
            reportTable.ref = 'D4';
            reportTable.commit();
            changeColumn(reportTable);
            reportTable.getColumn(1).style.font.color={argb:'FF118855'};
            tabular.getCell('E5').font.italic=true;
            const stockStyle = {showColumnStripes:false};
            const stock = tabular.addTable({
              name:'Stock',ref:'G1',totalsRow:true,style:stockStyle,
              columns:[{name:'Product'},{name:'Qty',totalsRowFunction:'sum'}],
              rows:[['Pen',2]]
            });
            tabular.getCell('H2').value=42;
            tabular.getCell('H3').value={formula:'H2*2',result:84};
            stock.showFirstColumn=true;
            stock.showLastColumn=true;
            stock.getColumn(1).filterButton=true;
            stock.commit();
            stock.getColumn(0).filterButton=true;
            stock.displayName='StockLabel';
            stockStyle.showColumnStripes=true;
            stock.showRowStripes=true;
            stockStyle.theme='TableStyleLight3';
            const original = tabular.addTable({
              name:'Current',ref:'J1',columns:[{name:'Item'},{name:'Units'}],
              rows:[['Paper',3]]
            });
            const units = tabular.tables.Current.getColumn(1);
            original.addColumn({name:'Type'},['Box'],1);
            units.column.name='Quantity';
            original.name='Revised';
            original.commit();
            import { addStyleExamples } from './test/style-examples.mjs';
            addStyleExamples(windows);
            import { addDecorationExamples } from './test/decoration-examples.mjs';
            addDecorationExamples(windows);
            const decorated = new stream.xlsx.WorkbookWriter({
              filename:process.argv[7]+'.decorated.xlsx',useStyles:true,useSharedStrings:true
            });
            addDecorationExamples(decorated);
            await decorated.commit();
            import { addOutlineExamples } from './test/outline-examples.mjs';
            addOutlineExamples(windows.addWorksheet('Grouping'));
            const priorities = windows.addWorksheet('Priorities');
            const expressionRule = priority => ({type:'expression',formulae:['TRUE'],priority});
            priorities.addConditionalFormatting({ref:'B2',rules:[expressionRule(2147483647),expressionRule(),expressionRule(1)]});
            priorities.addConditionalFormatting({ref:'C2',rules:[
              {type:'expression',formulae:[false],priority:3},
              {type:'cellIs',operator:'equal',formulae:[true],priority:4},
              {type:'cellIs',operator:'between',formulae:[false,true],priority:5},
            ]});
            priorities.addConditionalFormatting({ref:'E2',rules:[expressionRule(6)]});
            priorities.removeConditionalFormatting((group,i,groups) => i < groups.length-1 && group.ref);
            priorities.getCell('D2').dataValidation={type:'custom',formulae:[false]};
            priorities.getCell('D3').dataValidation={type:'list',formulae:[true]};
            priorities.properties.outlineProperties={summaryRight:false};
            import { addProtectionExamples } from './test/protection-examples.mjs';
            await addProtectionExamples(windows);
            import { addValueExamples } from './test/value-examples.mjs';
            const valueStream=new stream.xlsx.WorkbookWriter({
              filename:process.argv[7]+'.values.xlsx',useStyles:true,useSharedStrings:true
            });
            for(const target of [windows,valueStream]){
              const values=addValueExamples(target);
              values.getCell('C1').value={
                text:'Report',hyperlink:'https://example.org/report',tooltip:'Line 1\\nLine 2\\tValue\\rEnd'
              };
            }
            await valueStream.commit();
            import { addFormulaExamples } from './test/formula-examples.mjs';
            const expressions = new Workbook();
            addFormulaExamples(expressions);
            await expressions.xlsx.writeFile(process.argv[7]+'.formulas.xlsx');
            const expressionStream=new stream.xlsx.WorkbookWriter({filename:process.argv[7]+'.stream-formulas.xlsx'});
            addFormulaExamples(expressionStream);
            expressionStream.getWorksheet('Callback').getRow(2).commit();
            await expressionStream.commit();
            for (const state of ['frozen', 'split']) {
              windows.addWorksheet('Zero ' + state, {
                views: [{state, xSplit: 0, ySplit: 0, activeCell: 'C5'}],
              }).getCell('C5').value = 42;
            }
            const resetSheet = windows.addWorksheet('Before reset');
            resetSheet.getCell('A1').value=42;
            resetSheet.getCell('A1').name='ResetValue';
            resetSheet.name=undefined;
            await windows.xlsx.writeFile(process.argv[7] + '.windows.xlsx');
            const encodedSource = new Workbook();
            encodedSource.addWorksheet('Encoded').addRow(['梅',{formula:'6*7',result:42}]);
            const encodedCopy = await new Workbook().xlsx.load(
              Buffer.from(await encodedSource.xlsx.writeBuffer()).toString('base64'),{base64:true});
            await encodedCopy.xlsx.writeFile(process.argv[7]+'.encoded.xlsx');
            const oldCsv = Object.assign(new Stream(), {readable:true});
            const legacyBook = new Workbook();
            const readingCsv = legacyBook.csv.read(oldCsv, {sheetName:'Old input'});
            oldCsv.emit('data',Buffer.from('梅,'));
            oldCsv.emit('data',Buffer.from('42'));
            oldCsv.emit('end');
            await readingCsv;
            const oldXlsx = Object.assign(new Stream(), {readable:true});
            const readingXlsx = new Workbook().xlsx.read(oldXlsx);
            oldXlsx.emit('data',await legacyBook.xlsx.writeBuffer());
            oldXlsx.emit('end');
            await (await readingXlsx).xlsx.writeFile(process.argv[7]+'.legacy.xlsx');
            const partsBook = new Workbook();
            const partValues = await partsBook.xlsx.parseSharedStrings((async function*(){
              yield '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>';
              yield Buffer.from('東京 &amp; 梅');
              yield '</t></si></sst>';
            })());
            partsBook.addWorksheet('Text parts').addRow(partValues.values);
            const xmlSource = Object.assign(new Stream(),{readable:true});
            const directInput = new stream.xlsx.WorksheetReader({
              workbook:new Workbook(),id:1,entry:xmlSource,options:{worksheets:'emit'}
            });
            const directOutput = partsBook.addWorksheet('Direct input');
            directInput.on('row',row=>{directOutput.getRow(row.number).values=row.values;});
            const readingSheet = directInput.read();
            xmlSource.emit('data','<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>');
            xmlSource.emit('data',Buffer.from('<row r="3"><c r="A3" t="inlineStr"><is><t>東京</t></is></c><c r="B3"><v>42</v></c></row>'));
            xmlSource.emit('data','</sheetData></worksheet>');
            xmlSource.emit('end');
            await readingSheet;
            const sharedOwner = new stream.xlsx.WorkbookReader((async function*(){
              yield await partsBook.xlsx.writeBuffer({useSharedStrings:true});
            })());
            await sharedOwner.read();
            const ownerStrings = new stream.xlsx.WorksheetReader({
              workbook:sharedOwner,id:1,options:{worksheets:'emit', sharedStrings:'ignore'},
              iterator:(async function*(){
                yield '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="2"><c r="A2" t="s"><v>1</v></c><c r="B2" t="s"><v>0</v></c></row></sheetData></worksheet>';
              })()
            });
            const resolved = partsBook.addWorksheet('Shared labels');
            for await (const row of ownerStrings) resolved.getRow(row.number).values = row.values;
            await partsBook.xlsx.writeFile(process.argv[7]+'.part-text.xlsx');
            const walkBook = new Workbook();
            const liveWalk = walkBook.addWorksheet('SpliceWalk');
            const callbackRow = liveWalk.addRow(['a', , 'c', , 'e']);
            const visitedColumns = [];
            callbackRow.eachCell((cell, n) => {
              visitedColumns.push(n, cell.value);
              if (n === 1) callbackRow.splice(2, 0, 'b');
            });
            liveWalk.addRow(visitedColumns);
            const mergeWalk = walkBook.addWorksheet('MergeWalk');
            mergeWalk.getCell('B1').value = 'start';
            mergeWalk.getCell('B4').value = 'title';
            mergeWalk.mergeCells('B4:B6');
            const masterAddresses = [];
            mergeWalk.eachRow((row, n) => {
              masterAddresses.push(row.getCell(2).master.address);
              if (n === 1) mergeWalk.spliceRows(2, 2);
            });
            liveWalk.addRow(masterAddresses);
            const modelBook = new Workbook();
            const modelWalk = modelBook.addWorksheet('ModelWalk');
            modelWalk.getCell('A1').value = 'start';
            modelWalk.getCell('A3').value = 'old';
            modelWalk.mergeCells('A3:A5');
            const newModel = new Workbook().addWorksheet('ModelWalk');
            newModel.getCell('A1').value = 'new';
            const originalValues = [];
            modelWalk.eachRow((row, n) => {
              originalValues.push(row.getCell(1).value);
              if (n === 1) modelWalk.model = newModel.model;
            });
            modelBook.addWorksheet('Visited').addRow(originalValues);
            const insertRead = modelBook.addWorksheet('InsertRead');
            insertRead.columns = [{key:'label'}, {key:'copy'}];
            insertRead.addRows([['top'],['bottom']]);
            insertRead.insertRows(2, [{label:'first', get copy(){
              return insertRead.getCell('A2').value+' copy';
            }}, {get label(){
              return insertRead.getCell('B2').value+' second';
            }}]);
            const insertAppend = modelBook.addWorksheet('InsertAppend');
            insertAppend.columns = [{key:'label'}];
            insertAppend.addRows([['top'],['bottom']]);
            insertAppend.insertRows(2, [{get label(){
              insertAppend.addRow(['inner']);
              return 'outer';
            }}, ['second']]);
            const appendSheet = modelBook.addWorksheet('Append');
            appendSheet.columns = [{key:'label'}];
            appendSheet.addRows([['before'], {get label(){
              appendSheet.addRow(['inner']);
              return 'outer';
            }}, ['after']]);
            const decimalSheet = modelBook.addWorksheet('Decimals');
            decimalSheet.getColumn(4).key = '3';
            decimalSheet.addRow({3:'keyed'});
            decimalSheet.getCell(1,'3').value = 'coordinate';
            const keyCopy = modelBook.addWorksheet('KeyCopy');
            keyCopy.columns = [{key:'first',width:11}, {key:'later',width:22}];
            keyCopy.setColumnKey('alias', keyCopy.getColumn(2));
            keyCopy.deleteColumnKey('first');
            keyCopy.setColumnKey('later', keyCopy.getColumn(1));
            keyCopy.model = keyCopy.model;
            keyCopy.addRow({first:'ignored',later:'left',alias:'right'});
            const priority = modelBook.addWorksheet('Priority');
            const codeColumn = priority.getColumn(1);
            codeColumn.key = 'code';
            priority.setColumnKey('alias', codeColumn);
            const alternatives = {code:'original',alias:'alias'};
            priority.addRow(alternatives);
            codeColumn.key = codeColumn.key;
            priority.addRow(alternatives);
            priority.deleteColumnKey('alias');
            priority.setColumnKey('alias',codeColumn);
            codeColumn.defn = codeColumn.defn;
            priority.addRow(alternatives);
            const replacementKeys = modelBook.addWorksheet('Replacement keys');
            replacementKeys.columns=[{key:'item',header:'Item'},{key:'price',header:'Price',hidden:true,width:18}];
            replacementKeys.setColumnKey('cost',replacementKeys.getColumn(2));
            replacementKeys.spliceColumns(2,1,['Changed']);
            replacementKeys.addRow({item:'a',price:7});
            replacementKeys.addRow({item:'b',cost:9});
            const shiftedKeys = modelBook.addWorksheet('Shifted keys');
            shiftedKeys.columns=[{key:'item'},{key:'price',hidden:true,width:18}];
            shiftedKeys.setColumnKey('cost',shiftedKeys.getColumn(2));
            shiftedKeys.addRow(['old',1]);
            shiftedKeys.spliceColumns(2,0,['new']);
            shiftedKeys.addRow({item:'a',price:7,cost:9});
            const directSheet = modelBook.addWorksheet('Direct columns');
            directSheet.getCell('D2').value = 'last';
            const directColumns = directSheet.columns;
            directColumns[2].hidden = true;
            directColumns[1].width = 18;
            directSheet.getCell('F1');
            if (directColumns.length !== 6) throw Error('Column growth');
            const convertedSheet=modelBook.addWorksheet('Column ranges');
            const columnCodec=directSheet.getColumn(1).constructor;
            const converted=columnCodec.fromModel(convertedSheet,[
              {min:5,max:5,width:18,hidden:true},
              {min:2,max:3,width:15,style:{font:{bold:true}}}
            ]);
            const compact=columnCodec.toModel(converted);
            if(compact.length!==2 || compact[0].max!==3)throw Error('Column range conversion');
            convertedSheet.columns=converted.map(column=>column.defn);
            convertedSheet.addRow([1,2,3,4,5]);
            const spareHandles = modelBook.addWorksheet('Spare handles');
            spareHandles.columns = [{width:12},{width:13},{width:14}];
            spareHandles.addRow(['A','B','C']);
            spareHandles.spliceColumns(2,0,['new']);
            if (spareHandles.columns.length !== 5) throw Error('Spare handles');
            const sameStyle = modelBook.addWorksheet('Equivalent styles');
            sameStyle.getColumn(1).font = { bold:true, italic:true };
            sameStyle.getColumn(2).font = { italic:true, bold:true };
            if (!sameStyle.getColumn(1).equivalentTo(sameStyle.getColumn(2))) throw Error('Style order');
            sameStyle.addRow([1,2]);
            const linkedSheet = modelBook.addWorksheet('StyleLinks');
            const linkedOther = modelBook.addWorksheet('OtherLinks');
            const linkedFormat = {
              font:{bold:true},numFmt:'0%',alignment:{horizontal:'center'},
              border:{top:{style:'thin'}}, protection:{locked:true,hidden:false},
              fill:{type:'pattern',pattern:'solid',fgColor:{argb:'FF112233'}}
            };
            linkedSheet.addRow([1,2,3]);
            linkedOther.addRow([4]);
            linkedSheet.getCell('A1').style=linkedSheet.getCell('B1').style=linkedFormat;
            linkedOther.getCell('A1').style=linkedFormat;
            linkedSheet.getCell('C1').style=structuredClone(linkedFormat);
            linkedOther.getCell('B1').value=5;
            linkedOther.getCell('B1').style={...linkedFormat,numFmt:'0.00'};
            const detailSheet=modelBook.addWorksheet('DetailLinks');
            detailSheet.addRow([1,2,3,4]);
            const detailColor={argb:'FF112233'};
            const detailEdge={color:detailColor,style:'thin'};
            detailSheet.getCell('A1').style={font:{bold:true,color:detailColor},border:{left:detailEdge}};
            detailSheet.getCell('B1').style={font:{italic:true,color:detailColor},border:{right:detailEdge}};
            detailSheet.getCell('C1').fill={type:'pattern',pattern:'solid',fgColor:detailColor};
            detailSheet.getCell('D1').style=structuredClone(detailSheet.getCell('A1').style);
            const axisLinks=modelBook.addWorksheet('AxisLinks');
            axisLinks.addRow([1]);
            axisLinks.getColumn(1).width=20;
            const axisStyle={font:{bold:true},numFmt:'0%'};
            axisLinks.getCell('A1').style=axisLinks.getRow(1).style=axisLinks.getColumn(1).style=axisStyle;
            const labelsSheet=modelBook.addWorksheet('RichLinks');
            const modelRun={text:'Hello',font:{bold:true,color:{argb:'FF112233'}}};
            const modelLabel={richText:[modelRun,{text:'!'}]};
            labelsSheet.addRow([modelLabel,modelLabel,{richText:modelLabel.richText},
              {richText:[modelRun,{text:'?'}]},structuredClone(modelLabel)]);
            labelsSheet.getCell('E1').font=modelRun.font;
            labelsSheet.addRow([{richText:[]},{richText:[{text:''}]}]);
            const modelError={error:'#N/A'};
            const explicit=modelBook.addWorksheet('ExplicitExpressions');
            explicit.getCell('B1').value={formula:'A1+1',shareType:'shared',ref:'B1:B3',result:3};
            explicit.getCell('B2').value={sharedFormula:'B1',formula:'Z1+9',result:4};
            explicit.getCell('B3').value={sharedFormula:'B1',result:5};
            explicit.getCell('C2').value={sharedFormula:'C1',formula:'Z2+9',result:11};
            explicit.getCell('C3').value={sharedFormula:'C2',result:12};
            const nulls=modelBook.addWorksheet('NullResults');
            nulls.getCell('A1').value={formula:'X1',result:null};
            nulls.fillFormula('B1:B4','X1',[null,null,0,false]);
            const timeLimits=modelBook.addWorksheet('TimeLimits');
            timeLimits.dataValidations.add('B1:B3',{type:'time',formulae:[0.25,0.75],allowBlank:true});
            timeLimits.getCell('B4').dataValidation={type:'time',operator:'greaterThan',formulae:['TIME(10,0,0)']};
            timeLimits.getCell('B5').dataValidation={type:'time',operator:'lessThan',formulae:['$A$1']};
            const extraErrors=modelBook.addWorksheet('ExtraErrors');
            for(const error of ['#GETTING_DATA','#SPILL!','#CALC!','#FIELD!','#BLOCKED!','#UNKNOWN!','#BUSY!','#CONNECT!'])
              extraErrors.addRow([{error},{formula:'NA()',result:{error}}]);
            const errorLinks=modelBook.addWorksheet('ErrorLinks');
            errorLinks.addRow([modelError,modelError,{formula:'NA()',result:modelError},
              {formula:'1/0',result:modelError},structuredClone(modelError)]);
            const dateLinks=modelBook.addWorksheet('DateLinks');
            const {runInNewContext}=await import('node:vm');
            const modelDate=runInNewContext('new Date(Date.UTC(2020,0,2))');
            const modelWindow={x:10,y:-20,width:12000,height:24000,activeTab:0,firstSheet:0};
            modelBook.views=[modelWindow,modelWindow,{...modelWindow}];
            modelBook.created=modelBook.modified=modelBook.lastPrinted=modelDate;
            dateLinks.addRow([modelDate,{formula:'A1',result:modelDate},new Date(modelDate)]);
            dateLinks.getCell('B1').numFmt='yyyy-mm-dd';
            dateLinks.getCell('D1').dataValidation={type:'date',operator:'greaterThan',formulae:[modelDate]};
            const validationLinks=modelBook.addWorksheet('ValidationLinks');
            const modelRule={type:'whole',operator:'between',formulae:[1,10],allowBlank:true};
            validationLinks.dataValidations.model={A1:modelRule,B1:modelRule,C1:{...modelRule},D1:structuredClone(modelRule)};
            for(const key of ['A2','B2']) validationLinks.dataValidations.add(key, modelRule);
            for (const [n,year] of [2020,2021,2022,2022].entries())
              validationLinks.dataValidations.add('E'+(n+1),{type:'date',operator:'equal',formulae:[new Date(Date.UTC(year,0,1))]});
            errorLinks.getCell('A1').dataValidation=modelRule;
            const linkedExpression={type:'expression',formulae:['A1>0'],style:{font:{bold:true,color:{argb:'FF102030'}}}};
            const cfOne=modelBook.addWorksheet('RuleOne'),cfTwo=modelBook.addWorksheet('RuleTwo');
            cfTwo.getCell('B2').value=1;
            cfTwo.getCell('B2').style=linkedExpression.style;
            cfOne.addConditionalFormatting({ref:'A1',rules:[linkedExpression]});
            cfTwo.addConditionalFormatting({ref:'C1',rules:[linkedExpression]});
            cfTwo.addConditionalFormatting({ref:'D1',rules:[{...linkedExpression}]});
            cfTwo.addConditionalFormatting({ref:'E1',rules:[structuredClone(linkedExpression)]});
            const firstSettings=modelBook.addWorksheet('SetupOne'),secondSettings=modelBook.addWorksheet('SetupTwo');
            const tabPaint={argb:'FF102030'};
            firstSettings.properties=secondSettings.properties={...firstSettings.properties,tabColor:tabPaint,
              outlineProperties:{summaryBelow:false,summaryRight:true}};
            firstSettings.getCell('A1').value='Title';
            firstSettings.getCell('A1').font={color:tabPaint};
            firstSettings.views=secondSettings.views=[{state:'frozen',xSplit:1}];
            firstSettings.autoFilter=secondSettings.autoFilter={from:'A1',to:{row:3,column:2}};
            firstSettings.pageSetup=secondSettings.pageSetup={orientation:'landscape',margins:{left:.2,right:.2,top:.3,bottom:.3,header:.1,footer:.1}};
            firstSettings.headerFooter=secondSettings.headerFooter={oddHeader:'&CShared'};
            const tableLook={theme:'TableStyleMedium2',showRowStripes:true},tablePatch={font:{color:{argb:'FF102030'}}};
            for(const tab of [firstSettings,secondSettings])tab.addTable({name:'Items'+tab.name,ref:'A8',style:tableLook,
              columns:[{name:'Item',style:tablePatch}],rows:[['Pen']]});
            const recoveredSheet=modelBook.addWorksheet('Recovered');
            recoveredSheet.addRows([['Item','Qty'],['Pen',5],['Box',3],['Total',{formula:'SUM(B2:B3)',result:8}]]);
            const direct=modelBook.addWorksheet('DirectImport');
            direct.getCell('B2').value='Title';
            direct.getCell('C2').merge(direct.getCell('B2'));
            direct.getCell('B4').value='Neighbour';
            direct.getCell('C4').value='Master';
            direct.getCell('A4').merge(direct.getCell('C4'));
            const manualGroup=modelBook.addWorksheet('ManualGroup');
            manualGroup.getCell('C3').value={formula:'A3+1',result:0};
            manualGroup.getCell('E4').value={sharedFormula:'C3',result:false};
            const loadedBook=structuredClone(modelBook.model);
            const manualInput=loadedBook.worksheets.find(s=>s.name==='ManualGroup');
            Object.assign(manualInput.rows[0].cells[0],{shareType:'shared',si:0,
              range:{model:{top:3,left:3,bottom:4,right:5}}});
            for(const row of loadedBook.worksheets.find(s=>s.name==='DirectImport').rows)
              for(const cell of row.cells)delete cell.directMerge;
            const writtenSheet=loadedBook.worksheets.find(s=>s.name==='SetupOne');
            const writtenStyle=writtenSheet.tables[0].columns[0].style;
            Object.assign(writtenStyle,{numFmt:'0.000%',numFmtId:164});
            writtenSheet.conditionalFormattings=[{ref:'A9',rules:[{type:'expression',priority:1,
              formulae:['A9<>""'],style:writtenStyle}]}];
            const recoveredModel=loadedBook.worksheets.find(s=>s.name==='Recovered');
            recoveredModel.rowBreaks=[{id:2,max:16838,man:1},{id:3,min:1,max:7,man:0}];
            recoveredModel.pageSetup={margins:null,orientation:'landscape',paperSize:9,firstPageNumber:4,
              fitToPage:true,fitToWidth:0,fitToHeight:0};
            recoveredModel.tables=[{name:'RecoveredOrders',tableRef:'A1:B4',headerRow:true,totalsRow:true,
              columns:[{name:'Item',totalsRowLabel:'Total'},{name:'Qty',totalsRowFunction:'custom',
              style:{font:{bold:true},fill:null,border:null,alignment:null,protection:null,numFmt:{id:2,formatCode:'0.00'}}}]}];
            recoveredModel.conditionalFormattings=[{ref:'B2:B3',rules:[{type:'expression',priority:1,formulae:['B2>0'],
              style:{font:{italic:true},alignment:null,border:null,fill:null,protection:null,numFmt:null}}]}];
            modelBook.model=loadedBook;
            modelBook.getWorksheet('ManualGroup').getCell('C5').value={sharedFormula:'C3',result:7};
            const linkedTitle=modelBook.getWorksheet('DirectImport').getCell('C2');
            linkedTitle.value='Edited';
            linkedTitle.font={bold:true};
            const recoveredOrders=modelBook.getWorksheet('Recovered').getTable('RecoveredOrders');
            recoveredOrders.addRow(['Cup',7]);
            recoveredOrders.commit();
            const leftSettings=modelBook.getWorksheet('SetupOne'),rightSettings=modelBook.getWorksheet('SetupTwo');
            leftSettings.getTable('ItemsSetupOne').getColumn(0).style.font.color.argb='FF778899';
            leftSettings.conditionalFormattings[0].rules[0].style.numFmt='0.0000%';
            rightSettings.getTable('ItemsSetupTwo').showRowStripes=false;
            leftSettings.properties.defaultRowHeight=28;
            rightSettings.properties.outlineProperties.summaryRight=false;
            rightSettings.properties.tabColor.argb='FF778899';
            leftSettings.views[0].xSplit=3;
            rightSettings.autoFilter.to.row=6;
            leftSettings.pageSetup.margins.left=.8;
            rightSettings.headerFooter.oddHeader='&CChanged';
            modelBook.getWorksheet('DateLinks').getCell('B1').result.setUTCFullYear(2025);
            modelBook.views[0].activeTab=1;
            const copiedExpression=modelBook.getWorksheet('RuleOne').conditionalFormattings[0].rules[0];
            copiedExpression.formulae[0]='A1>10';
            modelBook.getWorksheet('RuleTwo').getCell('B2').font.italic=true;
            copiedExpression.style.font.color.argb='FF778899';
            const copiedRule=modelBook.getWorksheet('ErrorLinks').getCell('A1').dataValidation;
            copiedRule.allowBlank=false;
            copiedRule.formulae[1]=20;
            modelBook.getWorksheet('ErrorLinks').getCell('C1').result.error='#DIV/0!';
            const copiedLabel=modelBook.getWorksheet('RichLinks').getCell('A1').value;
            copiedLabel.richText[0].text='Bye';
            copiedLabel.richText.push({text:'~'});
            copiedLabel.richText[0].font.italic=true;
            const detailSource=modelBook.getWorksheet('DetailLinks').getCell('A1');
            detailSource.font.color.argb='FF445566';
            detailSource.border.left.style='medium';
            const copiedAxis=modelBook.getWorksheet('AxisLinks');
            copiedAxis.getCell('A1').numFmt='0.000';
            copiedAxis.getCell('A1').font.italic=true;
            copiedAxis.getCell('A2').value=2;
            modelBook.getWorksheet('StyleLinks').getCell('A1').numFmt='0.000';
            const componentCell=modelBook.getWorksheet('StyleLinks').getCell('A1');
            componentCell.font.italic=true;
            componentCell.alignment.horizontal='right';
            componentCell.border.top.style='thick';
            componentCell.protection.hidden=true;
            componentCell.fill.fgColor.argb='FFCCBB11';
            await modelBook.xlsx.writeFile(process.argv[7] + '.model-walk.xlsx');
            await walkBook.xlsx.writeFile(process.argv[7] + '.walk.xlsx');
            const axisBook=new Workbook();
            const axisSheet=axisBook.addWorksheet('Numbers');
            axisSheet.pageSetup.printArea='C:E';
            axisBook.addWorksheet('Print rows', {pageSetup:{printArea:'1:3'}}).getCell('B2').value=7;
            axisSheet.getColumn(1).numFmt='mm-dd-yy';
            axisSheet.getCell('A1').value=45000;
            axisSheet.getCell('A1').style={};
            axisSheet.getCell('A2').value={formula:'A1',result:45000};
            axisSheet.getCell('A2').style={};
            axisSheet.getCell('A3').value=45000;
            axisSheet.getCell('A4').value=45000;
            axisSheet.getCell('A4').numFmt='';
            axisSheet.getCell('B1').value=new Date('2025-01-02Z');
            axisSheet.getCell('B1').style.numFmt='';
            axisSheet.getCell('B2').value={formula:'B1',result:new Date('2025-01-02Z')};
            axisSheet.getCell('B2').numFmt='';
            for(const [row,color] of [[1,{}],[2,{argb:'FF112233',theme:3}]]){
              const cell=axisSheet.getCell(row,3);
              cell.value='Color';
              cell.font={bold:true,color};
              cell.fill={type:'pattern',pattern:'solid',fgColor:color};
              cell.border={left:{style:'thin',color}};
            }
            const axisCopy=await new Workbook().xlsx.load(await axisBook.xlsx.writeBuffer());
            await axisCopy.xlsx.writeFile(process.argv[7]+'.unstyled.xlsx');
            const dxfBook = new Workbook();
            const dxfSheet = dxfBook.addWorksheet('Table styles');
            const records = dxfBook.addWorksheet('Records');
            records.columns = [{key:'qty'}, {key:'sku'}, {key:'active'}];
            records.addRow({sku:'tail',qty:1});
            records.insertRows(1,[{sku:'first',qty:0,active:false},[2,'middle']]);
            const arrays = dxfBook.addWorksheet('Arrays');
            const inputRows = JSON.parse('[[7,null],[false,"tail"]]');
            arrays.addRows(inputRows);
            arrays.insertRows(2, inputRows);
            const fromFile = arrays.addTable({
              name:'FromFile',ref:'D1',columns:[{name:'Id'},{name:'Value'}],rows:inputRows,
            });
            fromFile.addRow(inputRows[0]);
            fromFile.addColumn({name:'Flag'},inputRows[1],1);
            fromFile.commit();
            const sparseSheet = dxfBook.addWorksheet('Sparse');
            for (const ref of ['B2','B3','B4','B5','B6','B7']) {
              sparseSheet.getCell(ref).value = 42;
              sparseSheet.getCell(ref).font = {italic:true};
            }
            const sparseTable=sparseSheet.addTable({
              name:'SparseItems',ref:'A1',
              columns:[{name:'First'},{name:'Qty',style:{font:{bold:true}}},{name:'Last'}],
              rows:[['L',,'R'],['L',undefined,'R'],['L',null,'R']],
            });
            sparseTable.addRow(['L',,'R']);
            sparseTable.addRow(['short']);
            sparseTable.addRow([]);
            sparseTable.commit();
            dxfSheet.addTable({
              name: 'Sales', ref: 'B2',
              columns: [{name:'Name'}, {name:'Qty', style:{font:{bold:true},numFmt:'0.00'}}],
              rows: [['A', 4]],
            });
            dxfSheet.getCell('C3').font = {italic: true};
            dxfSheet.getCell('C3').numFmt = '0.000';
            await dxfBook.xlsx.writeFile(process.argv[7] + '.table-dxf.xlsx');
            const dxfCopy = await new Workbook().xlsx.readFile(process.argv[7] + '.table-dxf.xlsx');
            const dxfTable = dxfCopy.getWorksheet().getTable('Sales');
            dxfTable.addRow(['B', 7]);
            dxfTable.commit();
            await dxfCopy.xlsx.writeFile(process.argv[7] + '.table-dxf-edit.xlsx');
            dxfTable.getColumn(1).style = {font:{italic:true},numFmt:'0.0000'};
            await dxfCopy.xlsx.writeFile(process.argv[7] + '.table-dxf-live.xlsx');
            const mergeBook = new Workbook();
            const mergeSheet = mergeBook.addWorksheet();
            mergeSheet.getCell('B2').value = '李, Ada';
            mergeSheet.mergeCells('B2:C3');
            await mergeBook.csv.writeFile(process.argv[7] + '.merged.csv');
            await mergeBook.csv.writeFile(process.argv[7] + '.mapped.csv', {
              formatterOptions: {
                headers: ['label', 'count'], writeHeaders: false, delimiter: ';',
                quoteColumns: {label: true}, transform: row => ({count: row.length, label: row[1]})
              }
            });
            mergeSheet.getCell('B2').font = { bold: true };
            mergeSheet.duplicateRow(3, 2, true);
            mergeSheet.eachRow(row => row.eachCell(cell => {
              if (cell.address === 'C3') cell.value = 'through follower';
            }));
            const defaultCopies = mergeBook.addWorksheet('Default copies');
            defaultCopies.addRows([['One'],['Two'],['Three'],['Four']]);
            defaultCopies.getCell('A1').font = {bold:true};
            defaultCopies.getRow(1).height = 42;
            defaultCopies.duplicateRow(1);
            defaultCopies.duplicateRow(1,undefined,true);
            const duplicated = mergeBook.addWorksheet('Duplicated');
            duplicated.addRow([1]).getCell(1).font={size:12};
            duplicated.duplicateRow(1,2,true);
            duplicated.getCell('A3').style = { font: { size: 13 } };
            duplicated.getCell('A2').font.size = 18;
            duplicated.getCell('A1').numFmt = '0.00';
            duplicated.getCell('A2').value = 2;
            const replaceGrid = mergeBook.addWorksheet('Replacements');
            replaceGrid.getCell('C4').value='Anchor';
            replaceGrid.mergeCells('C4:D5');
            replaceGrid.addTable({
              name:'Merchandise',ref:'F4',
              columns:[{name:'Key'},{name:'Units'}],rows:[['A',42]]
            });
            replaceGrid.fillFormula('I4:J5','G5*2',[84,1,2,3]);
            replaceGrid.spliceRows(1,1,['old','row']);
            replaceGrid.spliceColumns(1,1,['column']);
            replaceGrid.getRow(4).splice(1,1,'local');
            const groups = mergeBook.addWorksheet('Moved formulas');
            groups.fillFormula('C3:D4','A1+$B$2',[1,2,3,4]);
            groups.fillFormula('F3:G4','A1:B2*2',[2,4,6,8],'array');
            groups.insertRow(1,['Title']);
            groups.spliceColumns(1,0,[]);
            const directGroups = mergeBook.addWorksheet('Direct groups');
            for (const [address,followers] of [['C2',['D2']],['F3',['F4']],['H5',['I5','H6','I6']]]) {
              const master = directGroups.getCell(address);
              master.value = address;
              master.font = {italic:true};
              for (const follower of followers) directGroups.getCell(follower).merge(master);
            }
            directGroups.getCell('C8').value = 'start';
            directGroups.getCell('D8').value = 'keep';
            directGroups.getCell('E8').merge(directGroups.getCell('C8'));
            const linkedCopies = mergeBook.addWorksheet('Copied links');
            linkedCopies.getCell('C2').value = 'title';
            linkedCopies.getCell('C2').font = {bold:true};
            linkedCopies.getCell('E3').merge(linkedCopies.getCell('C2'));
            linkedCopies.getCell('G3').font = {italic:true};
            linkedCopies.getCell('G3').merge(linkedCopies.getCell('C2'),true);
            linkedCopies.getCell('A4').value = 'after';
            linkedCopies.duplicateRow(3,2,true);
            const sharedTail = mergeBook.addWorksheet('Shared tail');
            sharedTail.fillFormula('C3:E4','A1+$B$2',[1,2,3,0,false,6]);
            sharedTail.getCell('G3').value = {formula:'E1+1',result:10};
            sharedTail.getCell('I4').value = {sharedFormula:'G3',result:13};
            sharedTail.getCell('E4').font = {bold:true};
            sharedTail.getCell('A5').value = 'after';
            sharedTail.duplicateRow(4,2,true);
            const groupedCopies = mergeBook.addWorksheet('Copied formulas');
            groupedCopies.fillFormula('C3:E3','A1+1',[2,3,4]);
            groupedCopies.fillFormula('G3:I3','A1:C1*2',[2,4,6],'array');
            groupedCopies.getCell('A4').value = 'after';
            groupedCopies.getCell('D3').font = {bold:true};
            groupedCopies.duplicateRow(3,2,true);
            const tableDeletion = mergeBook.addWorksheet('Removed tables');
            for (const [name,ref] of [['DiscardedRows','C3'],['DiscardedColumns','C7'],['Survivor','E7']]) {
              tableDeletion.addTable({name,ref,totalsRow:true,columns:[{name:'Team'},{name:'Amount',totalsRowFunction:'sum',totalsRowResult:6,filterButton:true}],rows:[['A',2],['B',4]]});
            }
            tableDeletion.spliceRows(3,4);
            tableDeletion.spliceColumns(3,2);
            const removedFormulas = mergeBook.addWorksheet('Removed formulas');
            removedFormulas.fillFormula('C3:D4','A1+1',[2,3,4,5]);
            removedFormulas.fillFormula('F5:G6','A1:B2*2',[2,4,6,8],'array');
            removedFormulas.fillFormula('H5:I6','A1+2',[6,7,8,9]);
            removedFormulas.getCell('E5').value = 55;
            removedFormulas.spliceRows(3,2);
            removedFormulas.spliceColumns(6,2);
            const moves = mergeBook.addWorksheet('Moves');
            moves.getCell('C3').value = 123;
            moves.getCell('C3').font = { size: 12 };
            moves.getColumn(3).alignment={horizontal:'center'};
            const saved=moves.getCell('C3').style;
            const savedColumn=moves.getColumn(3).style;
            moves.spliceRows(2,0,['inserted']);
            moves.spliceColumns(2,1);
            saved.font.size=18;
            saved.numFmt='0.000';
            savedColumn.alignment.vertical='top';
            const shifted = mergeBook.addWorksheet('Shifted');
            shifted.getCell('B2').value = 'heading';
            shifted.mergeCells('B2:C3');
            shifted.getCell('B2').font = { bold: true };
            shifted.insertRows(2, [[1,'first'],[2,'second']]);
            shifted.getCell('C5').value = 'edited';
            const net = mergeBook.addWorksheet('Net change');
            net.getCell('C4').value = 'Title';
            net.getCell('C4').font = {bold:true};
            net.mergeCells('C4:D5');
            net.spliceRows(1,3,['first']);
            net.spliceRows(1,1,['new'],['second']);
            net.getCell('D4').value = 'Revised';
            const corners = mergeBook.addWorksheet('Corners');
            corners.mergeCells("'Other'!$C$5:$A$3");
            corners.getCell('C5').value = 'Top left';
            corners.mergeCellsWithoutStyle([10,2,8,4]);
            corners.getCell('D10').value = 'Crossed';
            const horizontal = mergeBook.addWorksheet('Horizontal');
            horizontal.getCell('D3').value = 'Title';
            horizontal.getCell('D3').font = {bold:true};
            horizontal.getCell('D3').note = 'note';
            horizontal.mergeCells('D3:F3');
            horizontal.getCell('G3').value = 'last';
            horizontal.getCell('D4').value = 'other';
            horizontal.getRow(3).splice(1,1);
            const removed = mergeBook.addWorksheet('Removed');
            removed.mergeCells('C3:D4');
            removed.getCell('C3').value = 'removed';
            removed.mergeCells('G5:H6');
            removed.getCell('G5').value = 'retained';
            removed.mergeCells('C7:D7');
            removed.spliceRows(3,2);
            removed.spliceColumns(3,2);
            removed.getCell('C3').value = 'independent';
            removed.getCell('D4').value = 42;
            const sideways = mergeBook.addWorksheet('Sideways');
            sideways.getCell('C4').value = 'Title';
            sideways.getCell('C4').font = {italic:true};
            sideways.mergeCells('C4:E5');
            sideways.spliceColumns(1,2,['first']);
            sideways.spliceColumns(1,1,['first'],['second'],['third']);
            sideways.getCell('F5').value = 'Revised';
            const live = mergeBook.addWorksheet('Callbacks');
            for (const key of ['A1','D1','A5']) live.getCell(key).value = key;
            live.eachRow(row => row.eachCell(cell => {
              if (cell.address === 'A1')
                for (const key of ['H1', 'C4', 'C1', 'A6']) live.getCell(key).value = key;
              cell.value = 'visited ' + cell.value;
            }));
            await mergeBook.xlsx.writeFile(process.argv[7] + '.copies.xlsx');
            const decoded = new Workbook();
            await decoded.csv.readFile(process.argv[6] + '.wide', {sheetName:'Wide',parserOptions:{encoding:'ucs2'}});
            await decoded.csv.readFile(process.argv[6] + '.latin', {sheetName:'Latin',parserOptions:{encoding:'binary'}});
            await decoded.xlsx.writeFile(process.argv[7] + '.decoded.xlsx');
            const settingsBook = new Workbook();
            const trimSettings = {trim:true, ignoreEmpty:true};
            await settingsBook.csv.readFile(process.argv[6]+'.settings', {
              parserOptions:trimSettings,
              map(value){trimSettings.trim=trimSettings.ignoreEmpty=false;return value;}
            });
            await settingsBook.csv.readFile(process.argv[6]+'.settings', {parserOptions:trimSettings});
            await settingsBook.xlsx.writeFile(process.argv[7]+'.settings.xlsx');
            const blanks = new Workbook();
            await blanks.csv.readFile(process.argv[6] + '.blanks');
            await blanks.xlsx.writeFile(process.argv[7] + '.blanks.xlsx');
            const tsv = new Workbook();
            await tsv.csv.readFile(process.argv[6] + '.tsv', {
              parserOptions: {delimiter:'\\t', quote:false},
              map: (value,index) => index === 1 ? JSON.parse(value) : value
            });
            await tsv.xlsx.writeFile(process.argv[7] + '.tsv.xlsx');
            mock.timers.enable({apis:['Date'], now:new Date(2024, 6, 13, 12)});
            try {
              const dates = new Workbook();
              await dates.csv.readFile(process.argv[6] + '.dates', {
                dateFormats:['MM-DD','HH:mm','DD [day]','MMMM','DD','YYYY-MM-DD MMMM',
                             'ddd D MMM YYYY','ddd, D MMM YYYY','D MMMM YYYY dddd','YYYY Q','YYYY [X]',
                             'YYYY-MM-DD HH:mm:ss.SS','YYYY-MM-DD HH:mm:ss.SSS',
                             '[true]', '[#N/A]', '[123]']
              });
              await dates.xlsx.writeFile(process.argv[7] + '.dates.xlsx');
            } finally {
              mock.timers.reset();
            }
            const scoped=await new Workbook().xlsx.readFile(process.argv[7]+'.names-input.xlsx');
            const west=scoped.getWorksheet("O'Brien");
            west.name="West, O'Brien";
            west.orderNo=2;
            scoped.getWorksheet('East').spliceRows(1,0,[0]);
            await scoped.xlsx.writeFile(process.argv[7]+'.names-output.xlsx');
            const byId = new Workbook();
            const {sheets, ...withoutTabs} = scoped.model;
            byId.model = withoutTabs;
            await byId.xlsx.writeFile(process.argv[7]+'.by-id.xlsx');
            const identityBook=new Workbook();
            identityBook.addWorksheet('Cover');
            const retainedTab=identityBook.addWorksheet('Destination',{state:'veryHidden'});
            const incomingTab=new Workbook().addWorksheet('Source',{state:'hidden'});
            incomingTab.getCell('B2').value=77;
            incomingTab.mergeCells('B2:C2');
            retainedTab.model={...incomingTab.model,merges:['C2:B2'],
              dataValidations:{'D6:F3':{type:'whole',operator:'between',formulae:[1,5]}}};
            await identityBook.xlsx.writeFile(process.argv[7]+'.identity.xlsx');
            const liveTabs=await new Workbook().xlsx.readFile(process.argv[7]+'.identity.xlsx');
            const liveCopy=new Workbook();
            liveCopy.model={
              ...liveTabs.model, worksheets:liveTabs.worksheets,
              themes:[liveTabs.model.themes.theme1.replace('4F81BD','EA0234')]
            };
            await liveCopy.xlsx.writeFile(process.argv[7]+'.live-tabs.xlsx');
            const settingsOnly=incomingTab.model;
            for(const key of ['state','tables','rows','conditionalFormattings','dataValidations','sheetProtection'])
              delete settingsOnly[key];
            settingsOnly.autoFilter='A1:B7';
            retainedTab.model=settingsOnly;
            await identityBook.xlsx.writeFile(process.argv[7]+'.settings-only.xlsx');
            const filterBook=await new Workbook().xlsx.readFile(process.argv[7]+'.filters-input.xlsx');
            const filterSheet=filterBook.getWorksheet('Sales & Returns');
            if (filterSheet.autoFilter!=='A1:B5' || !filterSheet.getRow(3).hidden)
              throw new Error('Missing list filter settings');
            filterSheet.getCell('B2').value=42;
            await filterBook.xlsx.writeFile(process.argv[7]+'.filters-output.xlsx');
            const staffBook=await new Workbook().xlsx.readFile(process.argv[7]+'.table-filter-input.xlsx');
            const staff=staffBook.getWorksheet().getTable('Staff');
            const team=staff.getColumn(0);
            if (team.filters.values[0]!=='R&D' || !team.filters.blank) throw new Error('Missing table filter');
            staff.addColumn({name:'ID'},[1,2,3],0);
            staff.commit();
            await staffBook.xlsx.writeFile(process.argv[7]+'.table-filter-output.xlsx');
            const paneBook=await new Workbook().xlsx.readFile(process.argv[7]+'.pane-input.xlsx');
            const paneView=paneBook.getWorksheet().views[0];
            if (paneView.state !== 'frozen' || paneView.activeCell !== 'D5' || !paneView.tabSelected)
              throw new Error('Selected frozen view');
            await paneBook.xlsx.writeFile(process.argv[7]+'.pane-output.xlsx');
            const withColumn = await new Workbook().xlsx.readFile(process.argv[7]+'.column-input.xlsx');
            const costs = withColumn.getWorksheet().getTable('Costs');
            const amount = costs.getColumn(1);
            if (amount.calculatedColumnFormula !== 'Costs[[#This Row],[Units]]*5' ||
                amount.calculatedColumnFormulaIsArray !== false)
              throw new Error('Missing calculated column');
            costs.ref='C4';
            costs.commit();
            await withColumn.xlsx.writeFile(process.argv[7]+'.column-output.xlsx');
            import {phoneticBytes} from './test/phonetic-fixture.mjs';
            for (const shared of [false,true]) {
              const guided = await new Workbook().xlsx.load(await phoneticBytes(shared));
              await guided.xlsx.writeFile(process.argv[7]+'.guided-'+Number(shared)+'.xlsx',{useSharedStrings:!shared});
            }
            import {localeBytes} from './test/accounting-fixture.mjs';
            const regional = await new Workbook().xlsx.load(await localeBytes({Workbook}));
            regional.getWorksheet().getCell('D1').value = 42;
            regional.getWorksheet().getCell('D1').numFmt = '0"_x0041_ & <"';
            regional.getWorksheet().model=structuredClone(regional.getWorksheet().model);
            const refreshed = await new Workbook().xlsx.load(await regional.xlsx.writeBuffer());
            if (refreshed.getWorksheet().getCell('D1').numFmt !== '0"_x0041_ & <"')
              throw new Error('Unexpected custom number format');
            await refreshed.xlsx.writeFile(process.argv[7]+'.regional.xlsx');
            const budget = await new Workbook().xlsx.readFile(process.argv[7]+'.accounting-input.xlsx');
            budget.getWorksheet().getCell('A2').font = { bold:true };
            const copiedBudget = new Workbook();
            copiedBudget.model = structuredClone(budget.model);
            await copiedBudget.xlsx.writeFile(process.argv[7]+'.accounting-output.xlsx');
            const scientific = await new Workbook().xlsx.readFile(process.argv[7]+'.scientific-input.xlsx');
            const measurement = scientific.getWorksheet().getCell('A1');
            if (measurement.numFmt !== '##0.0E+0' || measurement.value !== 45292.5)
              throw new Error('Unexpected scientific format');
            scientific.getWorksheet().getCell('B1').value = -12.25;
            scientific.getWorksheet().getCell('B1').numFmt = '#,##0.00 ;[Red](#,##0.00)';
            await scientific.xlsx.writeFile(process.argv[7]+'.scientific-output.xlsx');
            const clocks = await new Workbook().xlsx.readFile(process.argv[7]+'.clock-input.xlsx');
            const clock = clocks.getWorksheet();
            const instants = ['00:00:00.000', '12:00:00.000', '12:34:56.123'];
            for (const [i, time] of instants.entries()) {
              if (clock.getCell(1, i+1).value.toISOString() !== '1899-12-30T'+time+'Z')
                throw new Error('Unexpected imported time');
            }
            clock.getCell('E1').value = { formula: 'B1', result: clock.getCell('B1').value };
            clock.getCell('E1').numFmt = 'hh:mm:ss';
            await clocks.xlsx.writeFile(process.argv[7]+'.clock-output.xlsx');
            const csvBook = new Workbook();
            await csvBook.csv.readFile(process.argv[6], {map:value=>value});
            const optionsBook=new Workbook();
            const optionsSheet=optionsBook.addWorksheet();
            optionsSheet.getCell('A1').value=new Date('2024-07-10T00:00Z');
            optionsSheet.getCell('A3').value=new Date('2025-08-10T00:00Z');
            const dateSettings={dateFormat:'YYYY',dateUTC:true,formatterOptions:{transform(row){
              dateSettings.dateFormat='MM';dateSettings.includeEmptyRows=false;return row;
            }}};
            await optionsBook.csv.writeFile(process.argv[7]+'.years.csv',dateSettings);
            await optionsBook.csv.writeFile(process.argv[7]+'.months.csv',dateSettings);
            const liveRecords=new Workbook();
            await liveRecords.csv.readFile(process.argv[6],{map(value,i,row){
              if(i===0) row[1]=value+': '+row[1];
              return value;
            }});
            await liveRecords.csv.writeFile(process.argv[7]+'.records.csv',{map(value,i,row){
              if(i===0) row[1]+='!';
              return value;
            }});
            const edgeSheet=await csvBook.csv.read((async function*(){
              yield '1900-01-01T01:00:00+01:01,1900-01-01T01:00:00+01:00,9999-12-31T22:59:59-01:01';
            })());
            await csvBook.csv.writeFile(process.argv[7]+'.edges.csv',{
              sheetName:'',sheetId:edgeSheet.id,dateUTC:true
            });
            await csvBook.csv.writeFile(process.argv[7]);
            const selective = await new Workbook().xlsx.readFile(process.argv[4], {ignoreNodes:['autoFilter','dataValidations','tableParts','hyperlinks']});
            if(selective.getWorksheet().autoFilter || selective.getWorksheet().getCell('D5').dataValidation || selective.getWorksheet().getCell('A2').value!=='Example' || selective.getWorksheet('Archive').getTables().length) throw new Error('Selective import');
            const readRows = new stream.xlsx.WorkbookReader(process.argv[4], {styles:'cache'});
            const seen = [];
            for await (const tab of readRows) {
              for await (const row of tab) {
                seen.push([tab.name,row.number,row.getCell(1).value]);
                if(tab.name==='Sheet'&&row.number===1){
                  if(row.getCell(2).value!==false || row.getCell(3).value.toISOString()!=='2024-02-29T12:34:56.000Z' || row.getCell(4).formula!=='1+1')throw new Error('Streaming cell types');
                }
              }
            }
            if(JSON.stringify(seen)!==JSON.stringify([['Sheet',1,'inline 李'],['Sheet',2,'Example'],['Archive',1,'Name'],['Archive',2,'Pens']]))throw new Error('Streaming rows');
            const barInput = await new Workbook().xlsx.readFile(process.argv[4]+'.bar.xlsx');
            await barInput.xlsx.writeFile(process.argv[5]+'.bar.xlsx');
            const incoming = await new Workbook().xlsx.readFile(process.argv[4]);
            for (const [address, text] of [['P2',0],['Q2',false],['R2',12.5],['S2',true]]) {
              const value=incoming.getWorksheet().getCell(address).value;
              if (value.text!==text || value.tooltip!=='Label '+address || value.hyperlink!=='https://example.org/'+address)
                throw new Error('Lost scalar label in '+address);
            }
            const blankLink = incoming.getWorksheet().getCell('X2');
            if (blankLink.text!=='' || blankLink.value.text!=='' || blankLink.hyperlink!=='https://example.org/blank' ||
              blankLink.value.tooltip!=='Blank' || blankLink.numFmt!=='0.00') throw new Error('Wrong blank link');
            const linkedLabel = address => incoming.getWorksheet().getCell(address).value.text;
            if(linkedLabel('W2').getTime()!==Date.UTC(2024,3,18,12) || linkedLabel('U2').error!=='#REF!' ||
               linkedLabel('V2').richText[0].font.bold!==true) throw new Error('Wrong object hyperlink labels');
            const externalCell = incoming.getWorksheet().getCell('A2');
            if (externalCell.constructor.Types.Hyperlink !== externalCell.type ||
                !linkXml.toString().includes(incoming.xlsx.constructor.RelType.Hyperlink))
              throw new Error('Cell and relationship constants disagree with openpyxl input');
            const importedFormat = incoming.getWorksheet().properties;
            if (importedFormat.defaultRowHeight !== 16.5 || importedFormat.defaultColWidth !== 12.25 ||
                importedFormat.dyDescent !== 0) throw new Error('Unexpected imported worksheet format');
            if(incoming.getWorksheet().getCell('C2').hyperlink!=="#'Archive'!A1")throw new Error('Location-only link');
            if(incoming.getWorksheet().getCell('D2').hyperlink!=="#Items")throw new Error('Named hyperlink');
            if(incoming.getWorksheet().getCell('F2').hyperlink!=="#'Archive'!$C:$E")throw new Error('Whole column link');
            if(incoming.getWorksheet().getCell('G2').hyperlink!=="#1:3")throw new Error('Whole row link');
            if(incoming.getWorksheet().getCell('E2').hyperlink!=="#'Archive'!Item.Price")throw new Error('Sheet-qualified hyperlink');
            incoming.getWorksheet().getCell('B2').value = 'edited';
            if(incoming.getWorksheet().getCell('B2').note!=='From Python')throw new Error('Imported note');
            incoming.getWorksheet().getCell('B2').note='Edited note';
            incoming.getWorksheet().getCell('E5').note='Blank cell note';
            incoming.getWorksheet().getCell('E6').note={texts:[{text:'Bold',font:{bold:true}},{text:' normal'}]};
            if(incoming.language !== 'th-TH' || incoming.revision !== 42 || incoming.contentStatus !== 'Waiting & reviewed') throw new Error('Lost source metadata');
            if(incoming.title !== "From openpyxl") throw new Error("Missing title");
            incoming.getWorksheet('Archive').state = 'veryHidden';
            const archiveTable=incoming.getWorksheet('Archive').getTable('ArchiveList');
            archiveTable.addRow(['Ink',4]);
            archiveTable.commit();
            const archiveSheet=incoming.getWorksheet('Archive');
            archiveSheet.insertRow(1,['Supplies']);
            archiveSheet.spliceColumns(1,0,['Title']);
            incoming.creator = 'ExcelTS';
            incoming.views = [{x:100,y:150,width:12000,height:8000,activeTab:0}];
            incoming.calcProperties.fullCalcOnLoad = false;
            const sheet = incoming.getWorksheet();
            const richLabel={richText:[{text:'Initial',font:{bold:true}}]};
            sheet.getCell('A3').value = richLabel;
            richLabel.richText[0].text='Bold';
            sheet.getCell('A3').value.richText[0].font.color={argb:'FF118855'};
            sheet.getCell('A3').value.richText.push({text:' text'});
            sheet.getCell('B3').value = {error:'#REF!'};
            sheet.getCell('B3').value.error = '#N/A';
            sheet.getCell('C3').value = {formula:'NA()',result:{error:'#N/A'}};
            const revised = sheet.getCell('C3').value;
            revised.formula = '1/0';
            sheet.getCell('C3').value = revised;
            sheet.getCell('C3').result.error = '#DIV/0!';
            if (sheet.getCell('D8').dataValidation.type !== 'list') throw new Error('Validation missing');
            sheet.getCell('E4').dataValidation={type:'whole',operator:'between',formulae:[1,5]};
            sheet.getCell('E4').dataValidation.formulae[1] = 9;
            sheet.getCell('E4').dataValidation.prompt = 'Up to nine';
            sheet.getCell('D8').dataValidation.prompt = 'Select one';
            const hint = sheet.getCell('F8').dataValidation;
            if (hint.type !== 'any' || hint.formulae !== undefined || hint.prompt !== 'A & B')
              throw new Error('Expected an unrestricted validation');
            hint.prompt = 'Any <value>';
            const validationMap = sheet.dataValidations.model;
            validationMap.G4 = {type:'any',formulae:[],prompt:'Optional'};
            validationMap.H4 = {type:'whole',operator:'greaterThan',formulae:[5]};
            sheet.dataValidations.remove('H4');
            validationMap.I4 = {type:'any'};
            delete validationMap.I4;
            if (sheet.getCell('A1').name !== 'Items') throw new Error('Missing name');
            sheet.getCell('G3').sheetName = 'Archive';
            sheet.getCell('G3').name = 'TaxRate';
            sheet.getRow(3).outlineLevel=3;
            sheet.getRow(3).outlineLevel=undefined;
            sheet.getRow(4).addPageBreak(1, 12);
            sheet.getRow(4).hidden=true;
            sheet.getRow(4).outlineLevel=1;
            sheet.getColumn(6).hidden=true;
            sheet.getColumn(6).outlineLevel=2;
            sheet.getColumn(6).numFmt='0.00%';
            sheet.properties.outlineLevelCol=2;
            sheet.properties.tabColor={argb:'FF123456'};
            sheet.getCell('5','9').value='Merged';
            sheet.getCell('J5').font={italic:true};
            sheet.mergeCellsWithoutStyle('I5','J5');
            sheet.fillFormula('I2:J3','A1+$A1+A$1+$A$1',[[1,2],[3,4]]);
            sheet.fillFormula('K2:L3','A1:B2*2',[2,4,6,8],'array');
            const grid=incoming.addWorksheet('Grid');
            grid.addRows([[1,2],[3,4],[5,6]]);
            grid.getCell('B2').numFmt='0.00';
            grid.getRow(2).height=30;
            grid.getCell('B2').name='MovedQuantity';
            grid.insertRow(2,[7,8]);
            grid.duplicateRow(3,1,true);
            grid.spliceColumns(1,0,['a','b','c','d','e']);
            const header=grid.getCell('A1');
            header.font={name:'Aptos',strike:true,outline:true,underline:'double',color:{theme:4,tint:-0.25}};
            header.alignment={readingOrder:'rtl',textRotation:45,indent:2};
            header.protection={locked:false,hidden:false};
            const diagonal={up:true,down:true,style:'dashed',color:{indexed:1}};
            header.border={diagonal};
            header.fill={type:'gradient',gradient:'path',center:{left:0.1,top:0.35},stops:[{position:0,color:{argb:'FF112233'}},{position:1,color:{theme:3}}]};
            header.style.alignment.textRotation=-45;
            header.protection.hidden=true;
            diagonal.color.indexed=3;
            header.fill.center.left=0.15;
            grid.addConditionalFormatting({ref:'C5:B2',rules:[
              {type:'cellIs',operator:'between',formulae:[1,9],style:{font:{bold:true},fill:{type:'pattern',pattern:'solid',bgColor:{argb:'FFEEEEDD'}}}},
              {type:'timePeriod',timePeriod:'today'},
              {type:'top10',rank:3,bottom:true},
              {type:'top10',rank:25,percent:true},
              {type:'aboveAverage'},
              {type:'aboveAverage',aboveAverage:false},
              {type:'containsText',text:'say "yes" & go'},
              {type:'containsText',operator:'notContainsBlanks'},
              {type:'timePeriod',timePeriod:'tomorrow',formulae:['B2>DATE(2024,1,1)']}
            ]});
            const editedRule = grid.conditionalFormattings[0].rules[0];
            editedRule.formulae[1] = 12;
            editedRule.style.font.italic = true;
            const visuals=new Workbook();
            visuals.addWorksheet().addConditionalFormatting({ref:'B2:B9',rules:[
              {type:'colorScale',cfvo:[{type:'min'},{type:'max'}],color:[{argb:'FF000000'},{argb:'FFFFFFFF'}]},
              {type:'iconSet',iconSet:'3Arrows',reverse:true},
              {type:'iconSet',iconSet:'3Flags',custom:true,icons:[
                {iconSet:'3Arrows',iconId:2},{iconSet:'NoIcons'},{iconSet:'5Boxes',iconId:4}
              ]},
              {type:'dataBar',minLength:7,maxLength:90,showValue:false,color:{argb:'FF112233'},
                gradient:false,border:true,negativeBarColorSameAsPositive:false,negativeBarBorderColorSameAsPositive:false,
                borderColor:{argb:'FF223344'},negativeFillColor:{argb:'FF334455'},
                negativeBorderColor:{argb:'FF445566'},axisColor:{argb:'FF556677'}}
            ]});
            visuals.getWorksheet().addConditionalFormatting({ref:'C2:C9',rules:[
              {type:'iconSet',iconSet:'3TrafficLights',showValue:false,cfvo:[0,33,67].map(value=>({type:'percent',value}))},
              {type:'colorScale',cfvo:[{type:'num',value:0},{type:'percentile',value:50},{type:'formula',value:'MAX(C2:C9)'}],
                color:[{argb:'FFAA0000'},{theme:3,tint:0.25},{argb:'FF00AA00'}]}
            ]});
            await visuals.xlsx.writeFile(process.argv[5]+'.visual.xlsx');
            grid.addTable({name:'Totals',ref:'E2',totalsRow:true,style:{theme:'TableStyleDark2',showRowStripes:true},
              columns:[{name:'Item'},{name:'Quantity',filterButton:true,totalsRowFunction:'sum'}],rows:[['Pen',3],['Ink',4]]});
            await grid.protect('Synthetic 李',{spinCount:5,selectLockedCells:false,sort:true});
            incoming.addWorksheet('A1');
            incoming.addWorksheet('B2');
            sheet.fillFormula('M4:N5','SUM(A1:B2!C3,$A:B,$1:2)',[1,2,3,4]);
            sheet.addTable({name:'Costs',ref:'T1',columns:[{name:'Cost ] Q1'}],rows:[[1]]});
            sheet.fillFormula('O4:P5',"SUM(Costs[Cost '] Q1],C1)",[1,2,3,4]);
            sheet.fillFormula('Q4:R5','SUM(A : B,$D: E,1 :3,$5 : 7,A1 : B2,C:D 2:3)',[1,2,3,4]);
            for(const [i,name] of ['𐐀A1','A1𐐀','A1́','éA1'].entries())
              sheet.getCell(10,i+1).name = name;
            sheet.fillFormula('U4:V5','SUM(𐐀A1,A1𐐀,A1́,éA1,A1)',[1,2,3,4]);
            sheet.fillFormula('X4:Y5',"SUM([1]A1!B2,[2]A1:B2!C3,'[Book.xlsx]Q1 2025'!B2)",[1,2,3,4]);
            await incoming.xlsx.writeFile(process.argv[5]);
            await orderReport().xlsx.writeFile(process.argv[3]);
            await report(Workbook).xlsx.writeFile(process.argv[1]);
            for (const mode of [true,false]) {
              await datedReport(Workbook, mode).xlsx.writeFile(process.argv[1] + mode);
            }
            const simple = new Workbook();
            const simpleSheet = simple.addWorksheet();
            simpleSheet.addRow(['  text Ω ', {richText:[{font:{bold:true},text:'Bold'},{text:' text'}]},new Date('2024-06-01T00:00:00Z')]);
            simpleSheet.getCell('A1').font={italic:true};
            simpleSheet.getRow(3).model=simpleSheet.getRow(1).model;
            simpleSheet.getRow(5).model={cells:[
              {type:2,style:{},address:'B5',value:10},
              {type:2,style:{},value:20},
              {type:6,style:{},formula:'B5+C5',result:30},
              {type:2,style:{},address:'G5',value:40},
              {type:2,style:{},value:50}
            ]};
            const typedInput={address:{row:'2',col:'2',address:'B2',$col$row:'$B$2'},type:2,style:{},value:23,comment:{texts:[{text:'Declared'}]}};
            simpleSheet.getCell('B2').model=typedInput;
            simpleSheet.getRow(4).model={number:2,cells:[typedInput]};
            const simpleCopy = new Workbook();
            simpleCopy.model=simple.model;
            simpleCopy.getWorksheet().getCell('B3').value.richText[0].text='Edited';
            await simpleCopy.xlsx.writeFile(process.argv[1]+'.inline.xlsx',{useSharedStrings:false,useStyles:false,zip:{compression:'STORE'}});
            await editedReport(Workbook).xlsx.writeFile(process.argv[2]);
            """,
            str(target),
            str(edited),
            str(styled), str(incoming), str(outgoing), str(csv_in), str(csv_out),
        ],
        check=True,
    )
    for cached, expected in [(False, "=6*7"), (True, 42)]:
        tsv = load_workbook(str(csv_out) + ".tsv.xlsx", data_only=cached)
        assert tsv.active["A1"].value == '"李"'
        assert tsv.active["B1"].value == expected
        tsv.close()
    decoded = load_workbook(str(csv_out) + ".decoded.xlsx")
    assert list(decoded["Wide"].values) == [("李", "😀, snow", 42)]
    assert list(decoded["Latin"].values) == [("\x80", "café", 3)]
    decoded.close()
    settings = load_workbook(str(csv_out) + ".settings.xlsx")
    assert list(settings.worksheets[0].values) == [("李", "café"), ("next", "last")]
    assert list(settings.worksheets[1].values) == [
        (" 李 ", " café "), (None, None), (" next ", " last ")
    ]
    settings.close()
    blanks = load_workbook(str(csv_out) + ".blanks.xlsx")
    assert list(blanks.active.values) == [
        (1, "first"), (None, None), (None, None), (None, "next"), (7, "last"),
    ]
    blanks.close()
    # XLSX export stores the UTC instant of a local CSV date.
    dates = load_workbook(str(csv_out) + ".dates.xlsx")
    local = [datetime(2024, 2, 29), datetime(2024, 7, 13, 13, 14),
             datetime(2024, 7, 5), datetime(2024, 4, 1)]
    utc = [d.astimezone(timezone.utc).replace(tzinfo=None) for d in local]
    repeated = datetime(2024, 7, 10).astimezone(timezone.utc).replace(tzinfo=None)
    january = datetime(2024, 1, 1).astimezone(timezone.utc).replace(tzinfo=None)
    millis = datetime(2024, 7, 10, 15, 24, 17, 123000).astimezone(timezone.utc).replace(tzinfo=None)
    midnight = datetime(2024, 7, 13).astimezone(timezone.utc).replace(tzinfo=None)
    assert list(dates.active.values) == [
        (*utc, "02-30", 9, "2024-07-10 June", repeated, "Wed 10 Jul 2024", repeated, repeated,
         "2024 Q", january, "2024-07-10 15:24:17.SS", millis,
         midnight, False, midnight, "#REF!", 123)
    ]
    assert [dates.active.cell(1, col).data_type for col in range(16, 21)] == ["d", "b", "d", "e", "n"]
    dates.close()
    # openpyxl has no localized spelling for these formats. Inspect the
    # references independently and compare the stored numeric values.
    regional_ids = [*range(27, 37), *range(50, 63), *range(67, 71), 81]
    with ZipFile(str(csv_out) + ".regional.xlsx") as archive:
        regional_styles = ET.fromstring(archive.read("xl/styles.xml"))
        xfs = regional_styles.find("{*}cellXfs")
        custom = regional_styles.find("{*}numFmts/{*}numFmt")
        assert custom.get("formatCode") == '0"_x005F_x0041_ & <"'
        data = ET.fromstring(archive.read("xl/worksheets/sheet1.xml")).find("{*}sheetData")
        assert len(data) == len(regional_ids)
        for row, format_id in zip(data, regional_ids):
            a, b, c, *extra = row.findall("{*}c")
            if format_id == 27:
                assert len(extra) == 1 and extra[0].get("r") == "D1"
                assert xfs[int(extra[0].get("s"))].get("numFmtId") == custom.get("numFmtId")
            else:
                assert not extra
            for cell in (a, b):
                assert int(xfs[int(cell.get("s"))].get("numFmtId")) == format_id
            assert [float(cell.findtext("{*}v")) for cell in (a, b, c)] == [45292.5, 0.5, 45292.5]
            assert b.findtext("{*}f") == a.get("r")
    identity = load_workbook(str(csv_out) + ".identity.xlsx")
    assert identity.sheetnames == ["Cover", "Source"]
    assert identity["Source"].sheet_state == "veryHidden"
    assert identity["Source"]["B2"].value == 77
    assert "B2:C2" in identity["Source"].merged_cells
    imported_rule, = identity["Source"].data_validations.dataValidation
    assert str(imported_rule.sqref) == "D3:F6"
    assert (imported_rule.type, imported_rule.formula1, imported_rule.formula2) == ("whole", "1", "5")
    identity.close()
    live_copy = load_workbook(str(csv_out) + ".live-tabs.xlsx")
    assert live_copy.sheetnames == ["Cover", "Source"]
    assert live_copy["Source"]["B2"].value == 77
    assert live_copy["Source"].sheet_state == "veryHidden"
    assert "B2:C2" in live_copy["Source"].merged_cells
    assert b"EA0234" in live_copy.loaded_theme
    live_copy.close()
    settings_only = load_workbook(str(csv_out) + ".settings-only.xlsx")
    assert settings_only["Source"]["B2"].value is None
    assert "B2:C2" in settings_only["Source"].merged_cells
    assert settings_only["Source"].auto_filter.ref == "A1:B7"
    assert settings_only["Source"].sheet_state == "veryHidden"
    settings_only.close()
    by_id = load_workbook(str(csv_out) + ".by-id.xlsx")
    assert by_id.sheetnames == ["West, O'Brien", "East"]
    assert by_id["West, O'Brien"]["B1"].value == "=Rate*2"
    assert list(by_id["East"].defined_names["Rate"].destinations) == [("East", "$A$2")]
    assert list(by_id["West, O'Brien"].defined_names["Peer"].destinations) == [("East", "$A$2")]
    by_id.close()
    scoped = load_workbook(str(csv_out) + ".names-output.xlsx")
    assert scoped.sheetnames == ["East", "West, O'Brien"]
    global_rate = scoped.defined_names["Rate"]
    assert list(global_rate.destinations) == [("East", "$A$4")]
    assert global_rate.hidden is True and global_rate.comment == "Global & only"
    assert list(scoped["West, O'Brien"].defined_names["Peer"].destinations) == [("East", "$A$2")]
    assert "Peer" not in scoped.defined_names and "Peer" not in scoped["East"].defined_names
    revenue = scoped.defined_names["Revenue"]
    assert revenue.attr_text == revenue_formula and revenue.comment == "Net & fees"
    selection = scoped["West, O'Brien"].defined_names["Selection"]
    assert selection.attr_text == selected_formula and selection.hidden
    assert scoped["West, O'Brien"]["D1"].value == "=Selection"
    assert scoped["East"]["D2"].value == "=Revenue"
    amount_constant = scoped.defined_names["Amount"]
    assert float(amount_constant.attr_text) == -125 and amount_constant.comment == "Tax & fee"
    assert scoped.defined_names["Enabled"].attr_text == "TRUE"
    caption_constant = scoped["West, O'Brien"].defined_names["Caption"]
    assert caption_constant.attr_text == caption_text and caption_constant.hidden
    assert "Caption" not in scoped.defined_names and "Caption" not in scoped["East"].defined_names
    assert scoped["West, O'Brien"]["C1"].value == "=Caption"
    assert scoped["East"]["C2"].value == "=IF(Enabled,Amount,0)"
    east_rate = scoped["East"].defined_names["Rate"]
    assert east_rate.hidden and east_rate.comment == "Tax & fee"
    assert list(east_rate.destinations) == [("East", "$A$2")]
    west_rate = scoped["West, O'Brien"].defined_names["Rate"]
    assert west_rate.hidden is False and west_rate.attr_text == "'West, O''Brien'!$A$1"
    assert scoped["East"]["B2"].value == scoped["West, O'Brien"]["B1"].value == "=Rate*2"
    scoped.close()
    filtered = load_workbook(str(csv_out) + ".filters-output.xlsx")
    data = filtered["Sales & Returns"]
    assert data.auto_filter.ref == "A1:B5" and data["B2"].value == 42
    assert data.row_dimensions[3].hidden and data["A3"].value == "HR"
    assert data.sheet_properties.filterMode is True
    order = data.auto_filter.sortState
    assert order.ref == "A1:B5" and order.caseSensitive
    primary, secondary = order.sortCondition
    assert primary.ref == "B2:B5" and primary.descending
    assert secondary.ref == "A2:A5" and secondary.descending is False
    assert secondary.customList == "Sales,HR,R&D"
    field, amount_filter = data.auto_filter.filterColumn
    rules = amount_filter.customFilters
    assert amount_filter.colId == 1 and rules._and is True
    assert [(rule.operator, rule.val) for rule in rules.customFilter] == [("greaterThanOrEqual", "01"), ("lessThan", "4")]
    assert field.colId == 0 and field.hiddenButton is False and field.showButton is True
    assert field.filters.blank is True and field.filters.filter == ["Sales", "R&D"]
    dates = filtered["Calendar"]
    assert dates.row_dimensions[4].hidden and dates["A2"].value == datetime(2024, 2, 29, 8, 30, 5)
    options = dates.auto_filter.filterColumn[0].filters
    assert options.blank and options.calendarType == "gregorian" and options.filter == ["TBD"]
    group, = options.dateGroupItem
    assert group.dateTimeGrouping == "second" and (group.year, group.month, group.day) == (2024, 2, 29)
    assert (group.hour, group.minute, group.second) == (8, 30, 5)
    filtered.close()
    staff = load_workbook(str(csv_out) + ".table-filter-output.xlsx")
    roster = staff.active
    selections = roster.tables["Staff"].autoFilter
    assert selections.ref == "A1:C4" and roster["B1"].value == "Team"
    field, = [item for item in selections.filterColumn if item.filters is not None]
    assert field.colId == 1 and not field.hiddenButton and field.filters.blank is True
    assert field.filters.filter == ["R&D", "Sales"]
    month, = field.filters.dateGroupItem
    assert month.dateTimeGrouping == "month" and (month.year, month.month, month.day) == (2024, 2, None)
    names, = [column for column in selections.filterColumn if column.customFilters is not None]
    assert names.colId == 2 and names.customFilters._and is False
    assert [rule.val for rule in names.customFilters.customFilter] == ["A*", "C*"]
    assert roster.row_dimensions[3].hidden and roster["B3"].value == "HR"
    staff.close()
    pane_output = load_workbook(str(csv_out) + ".pane-output.xlsx")
    pane_view = pane_output.active.sheet_view
    assert pane_view.pane.state == "frozen" and pane_view.tabSelected is True
    assert pane_view.pane.topLeftCell == "B3" and pane_view.pane.activePane == "bottomRight"
    assert pane_view.selection[0].activeCell == "D5"
    pane_output.close()
    calculated = load_workbook(str(csv_out) + ".column-output.xlsx")
    costs = calculated.active.tables["Costs"]
    definition = costs.tableColumns[1].calculatedColumnFormula
    assert costs.ref == "C4:D6" and definition.text == body_formula and definition.array is False
    assert calculated.active["D5"].value == "=" + body_formula
    assert calculated.active["D6"].value == 17
    calculated.close()
    for shared in (0, 1):
        guided = load_workbook(str(csv_out) + f".guided-{shared}.xlsx", rich_text=True)
        assert guided.active["A1"].value == "東京"
        label = guided.active["B1"].value
        assert str(label) == "東京" and label[0].text == "東" and label[0].font.b
        guided.close()
    accounting = load_workbook(str(csv_out) + ".accounting-output.xlsx")
    for i, format_id in enumerate(accounting_ids, 1):
        amount = accounting.active.cell(i, 1)
        assert amount.value == -1234.56 and amount.number_format == BUILTIN_FORMATS[format_id]
    assert accounting.active["A2"].font.bold
    assert accounting.active["B1"].value is None
    assert accounting.active["B1"].number_format == BUILTIN_FORMATS[5]
    accounting.close()
    scientific = load_workbook(str(csv_out) + ".scientific-output.xlsx")
    assert scientific.active["A1"].value == 45292.5
    assert scientific.active["A1"].number_format == "##0.0E+0"
    assert scientific.active["B1"].value == -12.25
    # openpyxl spells the alignment padding in built-in 40 as "_)".
    assert scientific.active["B1"].number_format == BUILTIN_FORMATS[40]
    scientific.close()
    clocks = load_workbook(str(csv_out) + ".clock-output.xlsx", data_only=True)
    assert next(clocks.active.values) == (time(), time(12), time(12, 34, 56, 123000), 0.5, time(12))
    clocks.close()
    with Path(str(csv_out) + ".edges.csv").open(encoding="utf-8", newline="") as stream:
        assert list(csv.reader(stream)) == [
            ["1900-01-01T01:00:00+01:01", "1900-01-01T00:00:00Z", "9999-12-31T22:59:59-01:01"]
        ]
    with Path(str(csv_out) + ".years.csv").open(encoding="utf-8", newline="") as stream:
        assert list(csv.reader(stream)) == [["2024"], [], ["2025"]]
    with Path(str(csv_out) + ".months.csv").open(encoding="utf-8", newline="") as stream:
        assert list(csv.reader(stream)) == [["07"], ["08"]]
    with Path(str(csv_out) + ".records.csv").open(encoding="utf-8", newline="") as stream:
        assert list(csv.reader(stream)) == [[key, key + ": " + note + "!"] for key, note in records]
    with Path(str(csv_out) + ".merged.csv").open(encoding="utf-8", newline="") as stream:
        assert list(csv.reader(stream)) == [["", "李, Ada", "李, Ada"]] * 2
    with Path(str(csv_out) + ".mapped.csv").open(encoding="utf-8", newline="") as stream:
        assert list(csv.reader(stream, delimiter=";")) == [["李, Ada", "3"]] * 2
    components = load_workbook(str(csv_out) + ".components.xlsx")
    assert b"4F81BD" in components.loaded_theme and b"Cambria" in components.loaded_theme
    first, other = components.active[1]
    assert first.style_id != other.style_id
    assert (first.number_format, other.number_format) == ("0%", "0.0")
    for item in (first, other):
        assert item.font.sz == 17 and item.border.top.style == "double"
        assert item.fill.fgColor.rgb == "FF778899"
    components.close()
    walk_book = load_workbook(str(csv_out) + ".walk.xlsx")
    assert list(walk_book["SpliceWalk"].values) == [
        ("a", "b", None, "c", None, "e"),
        (1, "a", 2, "b", 4, "c"),
        ("B1", "B2", "B2", "B2", None, None),
    ]
    moved_title = walk_book["MergeWalk"]
    assert moved_title.max_row == 4
    assert moved_title["B2"].value == "title"
    assert str(moved_title.merged_cells) == "B2:B4"
    walk_book.close()
    model_book = load_workbook(str(csv_out) + ".model-walk.xlsx", rich_text=True)
    assert model_book["RichLinks"]["A2"].value == ""
    assert str(model_book["RichLinks"]["B2"].value) == ""
    labels = model_book["RichLinks"][1]
    assert [str(cell.value) for cell in labels] == ["Bye!~", "Bye!~", "Bye!~", "Bye?", "Hello!"]
    for index, cell in enumerate(labels):
        first_run = cell.value[0]
        assert first_run.font.b and bool(first_run.font.i) == (index < 4)
        assert first_run.font.color.rgb == "FF112233"
    assert labels[4].font.italic and labels[4].font.bold
    assert list(model_book["Visited"].values) == [("start", "old", "old", "old")]
    manual = model_book["ManualGroup"]
    assert [manual[address].value for address in ("C3", "E4", "C5")] == ["=A3+1", "=C4+1", "=A5+1"]
    assert manual["D4"].value is None
    assert list(model_book["ModelWalk"].values) == [("new",)]
    assert not model_book["ModelWalk"].merged_cells.ranges
    assert list(model_book["InsertRead"].values) == [
        ("top", None), ("first", "first copy"), ("first copy second", None), ("bottom", None)
    ]
    assert list(model_book["InsertAppend"].values) == [("top",), ("outer",), ("second",), ("bottom",), ("inner",)]
    assert list(model_book["Append"].values) == [("before",), ("outer",), ("inner",), ("after",)]
    assert list(model_book["Decimals"].values) == [(None, None, "coordinate", "keyed")]
    assert list(model_book["KeyCopy"].values) == [("left", "right")]
    replaced_keys = model_book["Replacement keys"]
    assert list(replaced_keys.values) == [("Item", "Changed"), ("a", 7), ("b", 9)]
    assert replaced_keys.column_dimensions["B"].hidden
    direct_columns = model_book["Direct columns"]
    assert direct_columns["D2"].value == "last" and direct_columns.max_column == 4
    assert direct_columns.column_dimensions["B"].width == 18
    assert direct_columns.column_dimensions["C"].hidden
    assert "F" not in direct_columns.column_dimensions
    converted_sheet = model_book["Column ranges"]
    assert converted_sheet.column_dimensions["B"].width == 15
    assert converted_sheet.column_dimensions["E"].hidden
    assert converted_sheet.column_dimensions["E"].width == 18
    assert [bool(cell.font.bold) for cell in converted_sheet[1]] == [False, True, True, False, False]
    spare_handles = model_book["Spare handles"]
    assert list(spare_handles.values) == [("A", "new", "B", "C")]
    assert spare_handles.max_column == 4 and "E" not in spare_handles.column_dimensions
    assert spare_handles.column_dimensions["D"].width == 14
    equivalent = model_book["Equivalent styles"]
    assert list(equivalent.values) == [(1, 2)]
    assert all(cell.font.bold and cell.font.italic for cell in equivalent[1])
    shifted_keys = model_book["Shifted keys"]
    assert list(shifted_keys.values) == [("old", "new", 1), ("a", 9, 7)]
    assert shifted_keys.column_dimensions["B"].hidden and shifted_keys.column_dimensions["C"].hidden
    assert shifted_keys.column_dimensions["C"].width == 18
    assert model_book["KeyCopy"].column_dimensions["B"].width == 22
    assert list(model_book["Priority"].values) == [("alias",), ("original",), ("original",)]
    assert [cell.number_format for cell in model_book["StyleLinks"][1]] == ["0.000", "0.000", "0%"]
    assert model_book["OtherLinks"]["A1"].number_format == "0.000"
    assert model_book["OtherLinks"]["A1"].font.bold
    linked_parts = model_book["OtherLinks"]["B1"]
    assert linked_parts.number_format == "0.00" and linked_parts.font.italic
    assert linked_parts.alignment.horizontal == "right" and linked_parts.protection.hidden
    assert linked_parts.border.top.style == "thick" and linked_parts.fill.fgColor.rgb == "FFCCBB11"
    details = model_book["DetailLinks"]
    assert details["A1"].font.bold and details["B1"].font.italic
    assert details["A1"].font.color.rgb == details["B1"].font.color.rgb == "FF445566"
    assert details["C1"].fill.fgColor.rgb == "FF445566"
    for edge in [details["A1"].border.left, details["B1"].border.right]:
        assert edge.style == "medium" and edge.color.rgb == "FF445566"
    assert details["D1"].border.left.style == "thin" and details["D1"].font.color.rgb == "FF112233"
    axis = model_book["AxisLinks"]
    for owner in [axis["A1"], axis["A2"], axis.column_dimensions["A"]]:
        assert owner.number_format == "0.000" and owner.font.bold and owner.font.italic
    assert axis.row_dimensions[1].number_format == "0%"
    assert axis.row_dimensions[1].font.bold and not axis.row_dimensions[1].font.italic
    independent = model_book["StyleLinks"]["C1"]
    assert not independent.font.italic and not independent.protection.hidden
    assert independent.alignment.horizontal == "center" and independent.border.top.style == "thin"
    assert independent.fill.fgColor.rgb == "FF112233"
    for tab, address in (("RuleOne", "A1"), ("RuleTwo", "C1"), ("RuleTwo", "D1"), ("RuleTwo", "E1")):
        expression, = model_book[tab].conditional_formatting[address]
        assert expression.formula == (["A1>0"] if address == "E1" else ["A1>10"])
        assert expression.dxf.font.bold and bool(expression.dxf.font.italic) == (address != "E1")
        assert expression.dxf.font.color.rgb == ("FF102030" if address == "E1" else "FF778899")
    linked_font = model_book["RuleTwo"]["B2"].font
    assert linked_font.italic and linked_font.color.rgb == "FF778899"
    linked_rules = model_book["ValidationLinks"].data_validations.dataValidation
    by_address = {str(rule.sqref): rule for rule in linked_rules}
    assert set(by_address) == {"A1:B2", "C1", "D1", "E1", "E2", "E3:E4"}
    for ref, year in (("E1", 2020), ("E2", 2021), ("E3:E4", 2022)):
        assert float(by_address[ref].formula1) == to_excel(datetime(year, 1, 1), model_book.epoch)
    for address, expected in zip(("A1", "B1", "C1", "D1"), ((False, "20"), (False, "20"), (True, "20"), (True, "10"))):
        rule, = [item for item in linked_rules if address in item.sqref]
        assert (rule.type, rule.formula1) == ("whole", "1")
        assert (rule.allowBlank, rule.formula2) == expected
    for tab in ["SetupOne", "SetupTwo"]:
        settings = model_book[tab]
        items = settings.tables["Items" + tab]
        assert items.ref == "A8:A9" and not items.tableStyleInfo.showRowStripes
        format_id = items.tableColumns[0].dataDxfId
        assert model_book._differential_styles[format_id].font.color.rgb == "FF778899"
        assert model_book._differential_styles[format_id].numFmt.formatCode == "0.0000%"
        if tab == "SetupOne":
            written_rule, = settings.conditional_formatting["A9"]
            assert written_rule.dxf.numFmt.formatCode == "0.0000%"
            assert written_rule.dxf.font.color.rgb == "FF778899"
        assert settings["A8"].font.color.rgb == settings["A9"].font.color.rgb == "FF778899"
        assert settings.sheet_format.defaultRowHeight == 28
        assert settings.sheet_properties.tabColor.rgb == "FF778899"
        assert settings.sheet_properties.outlinePr.summaryRight is False
        assert settings.freeze_panes == "D1"
        assert settings.auto_filter.ref == "A1:B6"
        assert settings.page_setup.orientation == "landscape" and settings.page_margins.left == .8
        assert settings.oddHeader.center.text == "Changed"
    assert model_book["SetupOne"]["A1"].font.color.rgb == "FF778899"
    assert [view.activeTab for view in model_book.views] == [1, 1, 0]
    metadata = model_book.properties
    assert metadata.created == metadata.modified == metadata.lastPrinted == datetime(2025, 1, 2)
    direct_import = model_book["DirectImport"]
    assert {str(r) for r in direct_import.merged_cells.ranges} == {"B2:C2"}
    assert direct_import["B2"].value == "Edited" and direct_import["B2"].font.bold
    assert direct_import["B4"].value == "Neighbour" and direct_import["C4"].value == "Master"
    axis_book = load_workbook(str(csv_out) + ".unstyled.xlsx", data_only=True)
    numbers = axis_book["Numbers"]
    assert numbers.print_area == "'Numbers'!$C$1:$E$1048576"
    assert axis_book["Print rows"].print_area == "'Print rows'!$A$1:$XFD$3"
    assert axis_book["Print rows"]["B2"].value == 7
    assert numbers.max_row == 4 and axis_book["Print rows"].max_column == 2
    assert numbers["A1"].value == numbers["A2"].value == 45000
    assert numbers["A1"].number_format == numbers["A2"].number_format == "General"
    assert numbers["A3"].value == datetime(2023, 3, 15)
    assert numbers.column_dimensions["A"].number_format == "mm-dd-yy"
    assert numbers["A4"].value == 45000 and numbers["A4"].number_format == "General"
    assert numbers["B1"].value == numbers["B2"].value == datetime(2025, 1, 2)
    assert numbers["B1"].number_format == numbers["B2"].number_format == "mm-dd-yy"
    for ref, kind, expected in [("C1", "auto", True), ("C2", "rgb", "FF112233")]:
        cell = numbers[ref]
        for color in (cell.font.color, cell.fill.fgColor, cell.border.left.color):
            assert color.type == kind and color.value == expected
    axis_book.close()
    recovered = model_book["Recovered"]
    assert recovered.tables["RecoveredOrders"].ref == "A1:B5"
    assert recovered.page_setup.orientation == "landscape"
    assert int(recovered.page_setup.paperSize) == 9 and recovered.page_setup.firstPageNumber == 4
    assert recovered.page_setup.fitToWidth == recovered.page_setup.fitToHeight == 0
    assert recovered.page_margins.left == recovered.page_margins.right == 0.7
    assert recovered.page_margins.top == recovered.page_margins.bottom == 0.75
    assert [(b.id, b.min, b.max, b.man) for b in recovered.row_breaks.brk] == [
        (2, 0, 16383, True), (3, 1, 7, False)
    ]
    assert list(recovered.values) == [("Item", "Qty"), ("Pen", 5), ("Box", 3), ("Cup", 7), ("Total", "=SUM(B2:B3)")]
    assert recovered["B4"].font.bold and recovered["B4"].number_format == "0.00"
    rule, = recovered.conditional_formatting["B2:B3"]
    assert rule.formula == ["B2>0"] and rule.dxf.font.italic
    date_links = model_book["DateLinks"]
    assert [cell.value for cell in date_links[1][:3]] == [datetime(2025, 1, 2), "=A1", datetime(2020, 1, 2)]
    bound, = date_links.data_validations.dataValidation
    assert str(bound.sqref) == "D1" and bound.type == "date"
    assert float(bound.formula1) == (datetime(2025, 1, 2) - model_book.epoch).days
    extra_codes = ["#GETTING_DATA", "#SPILL!", "#CALC!", "#FIELD!", "#BLOCKED!", "#UNKNOWN!", "#BUSY!", "#CONNECT!"]
    for index, code in enumerate(extra_codes, 1):
        direct, formula = model_book["ExtraErrors"][index]
        assert direct.data_type == "e" and direct.value == code
        assert formula.data_type == "f" and formula.value == "=NA()"
    times = {str(rule.sqref): rule for rule in model_book["TimeLimits"].data_validations.dataValidation}
    assert set(times) == {"B1:B3", "B4", "B5"}
    assert all(rule.type == "time" for rule in times.values())
    limits = times["B1:B3"]
    assert limits.allowBlank and limits.operator is None
    assert (limits.formula1, limits.formula2) == ("0.25", "0.75")
    assert (times["B4"].operator, times["B4"].formula1) == ("greaterThan", "TIME(10,0,0)")
    assert (times["B5"].operator, times["B5"].formula1) == ("lessThan", "$A$1")
    explicit = model_book["ExplicitExpressions"]
    assert [cell.value for cell in explicit["B"]] == ["=A1+1", "=Z1+9", "=A3+1"]
    assert [cell.value for cell in explicit["C"]] == [None, "=Z2+9", "=Z3+9"]
    nulls = model_book["NullResults"]
    assert nulls["A1"].value == "=X1"
    assert [cell.value for cell in nulls["B"]] == ["=X1", "=X2", "=X3", "=X4"]
    error_links = model_book["ErrorLinks"]
    assert [cell.value for cell in error_links[1]] == ["#DIV/0!", "#DIV/0!", "=NA()", "=1/0", "#N/A"]
    assert [cell.data_type for cell in error_links[1]] == ["e", "e", "f", "f", "e"]
    model_book.close()
    cached_book = load_workbook(str(csv_out) + ".model-walk.xlsx", data_only=True)
    manual_cache = cached_book["ManualGroup"]
    assert manual_cache["C3"].value == 0 and manual_cache["E4"].value is False
    assert manual_cache["C5"].value == 7
    assert cached_book["DateLinks"]["B1"].value == datetime(2025, 1, 2)
    for index, code in enumerate(extra_codes, 1):
        direct, cached = cached_book["ExtraErrors"][index]
        assert direct.data_type == cached.data_type == "e"
        assert direct.value == cached.value == code
    explicit = cached_book["ExplicitExpressions"]
    assert [cell.value for cell in explicit["B"]] == [3, 4, 5]
    assert [cell.value for cell in explicit["C"]] == [None, 11, 12]
    uncached = cached_book["NullResults"]
    assert uncached["A1"].value is None and uncached["B1"].value is None
    assert uncached["B2"].value is None and uncached["B3"].value == 0
    assert uncached["B4"].value is False
    cached_errors = cached_book["ErrorLinks"][1]
    assert [cell.value for cell in cached_errors] == ["#DIV/0!"] * 4 + ["#N/A"]
    assert all(cell.data_type == "e" for cell in cached_errors)
    cached_book.close()
    text_parts = load_workbook(str(csv_out) + ".part-text.xlsx")
    assert text_parts["Text parts"]["A1"].value == "東京 & 梅"
    assert text_parts["Direct input"]["A1"].value is None
    assert text_parts["Direct input"]["A3"].value == "東京"
    assert text_parts["Direct input"]["B3"].value == 42
    assert text_parts["Shared labels"]["A2"].value == "東京"
    assert text_parts["Shared labels"]["B2"].value == "東京 & 梅"
    legacy_input = load_workbook(str(csv_out) + ".legacy.xlsx")
    assert legacy_input["Old input"]["A1"].value == "梅"
    assert legacy_input["Old input"]["B1"].value == 42
    for data_only, expected in ((False, "=6*7"), (True, 42)):
        encoded = load_workbook(str(csv_out) + ".encoded.xlsx", data_only=data_only)
        assert encoded["Encoded"]["A1"].value == "梅"
        assert encoded["Encoded"]["B1"].value == expected
    windows = load_workbook(str(csv_out) + ".windows.xlsx")
    assert [v.visibility for v in windows.views] == ["visible", "hidden", "veryHidden"]
    view = windows.views[0]
    assert (view.xWindow, view.yWindow, view.windowWidth, view.windowHeight) == (0, 0, 12000, 24000)
    assert (view.visibility, view.activeTab) == ("visible", 0)
    assert windows.epoch == datetime(1904, 1, 1)
    assert "Empty" not in windows.defined_names
    assert list(windows.defined_names["Separate"].destinations) == [("Window", "$D$5")]
    assert list(windows.defined_names)[:2] == ["Earlier", "Later"]
    for label in ["Earlier", "Later"]:
        assert list(windows.defined_names[label].destinations) == [("Window", "$A$1")]
    assert list(windows.defined_names["Punctured"].destinations) == [
        ("Window", "$A$1:$A$4"), ("Window", "$B$1:$D$1"),
        ("Window", "$C$2:$D$4"), ("Window", "$B$3:$B$4"),
    ]
    assert windows.calculation.fullCalcOnLoad
    assert windows.sheetnames[:3] == ["Window", "Split", "Frozen"]
    reset_name = f"sheet{len(windows.sheetnames)}"
    assert windows.sheetnames[-1] == reset_name and windows[reset_name]["A1"].value == 42
    assert list(windows.defined_names["ResetValue"].destinations) == [(reset_name, "$A$1")]
    jump = windows["Split"]["A2"].hyperlink
    assert jump.target == jump.location == "#Split!H7:D3"
    assert str(windows["Split"].print_area) == "'Split'!$C$1:$H$8"
    assert not windows["Frozen"].print_area
    assert list(windows.defined_names["FilterStart"].destinations) == [("Split", "$D$3")]
    endpoints = windows["Range lookup"]
    assert endpoints.max_row == endpoints.max_column == 4
    assert endpoints["A1"].value == "start" and endpoints["D4"].value == "reversed"
    assert endpoints["B2"].value is None and not endpoints.merged_cells.ranges
    assert windows.active["A1"].value == datetime(2024, 1, 1)
    assert windows.active.sheet_properties.tabColor.rgb == "FFFF0000"
    assert windows.active.sheet_format.defaultRowHeight == 22
    assert windows.active.freeze_panes == "B2"
    assert windows.active.sheet_view.showGridLines is False
    assert str(windows.active.page_setup.paperSize) == "8"
    assert windows.active.page_setup.orientation == "landscape"
    assert str(windows.active.print_area) == "'Window'!$A$1:$G$10,'Window'!$A$11:$G$20"
    assert windows.active.print_title_rows == "$1:$3"
    assert windows.active.print_title_cols == "$A:$C"
    assert windows.active.HeaderFooter.differentFirst
    assert windows.active.HeaderFooter.differentOddEven
    assert windows.active.firstHeader.center.text == "Hello Exceljs"
    assert windows.active.evenFooter.center.text == "&A"
    assert windows.active.oddHeader.center.color == "CCCCCC"
    assert windows.active.oddHeader.center.font == "Aril"
    assert windows.active.oddHeader.center.text == "52 exceljs"
    footer = windows.active.oddFooter
    assert (footer.left.text, footer.center.text, footer.right.text) == ("exceljs", "&F", "Page &P")
    assert windows["Frozen"].sheet_view.tabSelected is True
    assert windows["Frozen"].sheet_view.zoomScale == 123
    assert windows["Split"].sheet_view.showGridLines is False
    for name, state, x, y, pane, ref in [
        ("Frozen", "frozen", 2, 3, "bottomRight", "A3:L5"),
        ("Split", "split", 2000, 3000, "topRight", "D3:H7"),
    ]:
        sheet_view = windows[name].sheet_view
        assert sheet_view.workbookViewId == 0
        assert sheet_view.pane.state == state
        assert (sheet_view.pane.xSplit, sheet_view.pane.ySplit) == (x, y)
        assert sheet_view.pane.topLeftCell == "G10"
        assert sheet_view.pane.activePane == pane
        selection, = sheet_view.selection
        assert (selection.pane or "topLeft") == pane
        assert selection.activeCell == str(selection.sqref) == "A1"
        assert windows[name].auto_filter.ref == ref
    for state, pane, origin in [("frozen", "bottomLeft", "A1"), ("split", "topLeft", None)]:
        view = windows["Zero " + state].sheet_view
        assert view.pane.state == state and view.pane.activePane == pane
        assert view.pane.topLeftCell == origin
        assert view.pane.xSplit is None and view.pane.ySplit is None
        selection, = view.selection
        assert (selection.pane or "topLeft") == pane and selection.activeCell == "C5"
    cut, inserted = windows["Cut"], windows["Insert"]
    assert (cut.max_column, inserted.max_column) == (5, 6)
    assert cut.column_dimensions["C"].width == 9
    assert cut.column_dimensions["C"].outlineLevel == 1
    assert not cut.column_dimensions["C"].hidden
    assert cut["E11"].value == inserted["F11"].value == 11
    assert cut["E11"].comment.text == inserted["F11"].comment.text == "Prime"
    assert inserted["A1"].value == "Id" and inserted["B1"].value == "Name"
    assert [cell.value for cell in inserted[5]] == [None, None, 5, "five", 5, 5]
    assert all(cell.value is None for cell in inserted[6])
    column_defs = windows["Column definitions"]
    assert column_defs.column_dimensions["A"].number_format == "0.00"
    assert column_defs.column_dimensions["B"].hidden
    assert column_defs["B1"].number_format == "0.0" and column_defs["B1"].value == "Retained"
    assert column_defs["B2"].number_format == "General" and column_defs["B2"].value == 3
    assert column_defs["A1"].number_format == "0.0" and column_defs["A1"].value == "Amount"
    assert column_defs["A2"].number_format == "0.00" and column_defs["A2"].value == 2
    assert all(column_defs[cell].font.bold and column_defs[cell].font.italic for cell in ("A1", "A2"))
    inherited = windows["Rows"]
    assert inherited["A3"].value == 3
    assert inherited.max_row == 3
    assert inherited["B2"].value == 3 and inherited["B3"].value == 4
    assert inherited["C3"].value == datetime(2024, 2, 29, 12)
    assert inherited.row_dimensions[3].height == 19
    for address in ("B2", "B3"):
        assert inherited[address].font.bold and inherited[address].number_format == "0.00"
    page_break, = inherited.row_breaks.brk
    assert (page_break.id, page_break.min, page_break.max) == (3, 0, 16383)
    heading = windows["Inherited title"]
    assert str(heading.merged_cells) == "A1:B1" and heading["A1"].value == "Heading"
    assert heading["A1"].font.bold and heading.column_dimensions["B"].number_format == "0.000"
    assert heading["B2"].value == 5 and heading["B2"].number_format == "General"
    assert windows["Titles"]["C3"].value == 3
    assert windows["Titles"]["C3"].font.italic
    assert str(windows["Titles"].merged_cells) == "B1:D2"
    released = windows["Released cells"]
    assert released["G1"].value == "unmerged"
    assert not released.merged_cells.ranges
    assert released.max_row == 1 and released.max_column == 7
    cells = windows["Cell styles"]
    assert cells["F2"].style_id == cells["G2"].style_id
    assert cells["G2"].font.sz == 20 and cells["G2"].number_format == "0.000"
    assert cells["C3"].value == datetime(1968, 6, 1)
    assert cells["A4"].value == "Hello, World!"
    assert (cells["A4"].font.name, cells["A4"].font.sz) == ("Arial", 12)
    assert cells["B5"].value == "Separate" and cells["B5"].font.italic
    assert str(cells.merged_cells) == "K10:M12"
    assert cells["K10"].value == "Group" and cells["K10"].font.bold
    assert windows["Active styles"]["B2"].font.italic
    assert windows["Active styles"]["B2"].font.bold
    assert windows["Active styles"]["B2"].number_format == "0.000"
    assert str(windows["Active styles"].merged_cells) == "B2:D4"
    defaults = windows["Cleared styles"]
    assert defaults["B2"].font.italic and not defaults.merged_cells.ranges
    assert defaults["C3"].number_format == "0.00" and defaults["C3"].value is None
    assert defaults["C4"].font.bold and defaults["C4"].number_format == "0.00"
    assert defaults["D4"].font.bold and not defaults["D4"].font.italic
    standalone = windows["Standalone row"]
    assert standalone["K10"].value == "Group" and standalone["K10"].font.bold
    assert standalone["J2"].value == "cleared"
    assert not standalone.merged_cells.ranges and standalone.max_column == 11
    for name in ("Previous", "Original"):
        sheet = windows[name]
        for row in (2, 3):
            source = 1 if name == "Previous" else row
            assert sheet.row_dimensions[row].height == 18 + source
            assert sheet.cell(row, 2).value == 2 * row + 1
            assert sheet.cell(row, 2).number_format == "0.00"
            for col in (2, 3, 4):
                assert sheet.cell(row, col).font.name == f"Source{source}"
            assert sheet.cell(row, 3).value is None
            assert sheet.cell(row + 2, 1).value == row
    assert [cell.value for cell in windows["Spliced"][3]] == [1, 2, 5, "new value 1", "new value 2"]
    assert windows["Spliced"]["A5"].value == 7
    assert windows['Dependent']['B5'].value == '=B4+1'
    assert windows['Dependent']['F2'].value == '=E1+1'
    caches = load_workbook(str(csv_out) + ".windows.xlsx", data_only=True)
    assert [caches['Dependent'].cell(row, 2).value for row in range(2, 6)] == [1, 2, 3, 4]
    assert [caches['Dependent'][key].value for key in ['E2','F2','E3','F3']] == [1,None,3,4]
    caches.close()
    headed = windows['Live headers']
    assert [cell.value for cell in headed['A']] == ['Original','Second',None]
    assert [cell.value for cell in headed['B']] == ['Revised','Second','Third']
    cleared = windows['Column blanks']
    assert cleared['A1'].value is None and cleared['A1'].font.bold
    assert cleared['A1'].comment.text == 'retained'
    assert (cleared['A2'].value, cleared['A3'].value) == ('keep', 'new')
    heights = windows['Heights']
    assert [heights.row_dimensions[r].height for r in range(1,6)] == [11,22,33,22,44]
    assert [cell.value for cell in heights['A']] == [11,'first','second','replacement',44]
    assert list(windows.defined_names["thing2"].destinations) == [("Rules", "$A$1")]
    assert sorted(windows.defined_names["FrontEdit"].destinations) == [("Rules","$A$1"),("Rules","$B$5")]
    assert list(windows.defined_names["Reversed"].destinations) == [("Rules","$C$3")]
    assert list(windows.defined_names["CopyPoints"].destinations) == [("Rules","$D$1")]
    assert sorted(windows.defined_names["FillCheck"].destinations) == [("Rules","$B$3"),("Rules","$D$3")]
    assert sorted(windows.defined_names["Appended"].destinations) == [("Rules","$A$2"),("Rules","$B$1")]
    assert sorted(windows.defined_names["Selection"].destinations) == [("Rules", "$A$7"), ("Rules", "$D$4")]
    assert sorted(windows.defined_names["Sideways"].destinations) == [("Rules","$B$2"),("Rules","$B$4"),("Rules","$E$2")]
    assert sorted(windows.defined_names["Shifted"].destinations) == [("Rules","$B$2"),("Rules","$C$5")]
    assert "Plain" not in windows.defined_names
    assert "PI" not in windows.defined_names and "thing1" not in windows.defined_names
    rules = {str(r.sqref): r for r in windows["Rules"].data_validations.dataValidation}
    assert len(rules) == 6
    assert rules["A1"].formula1 == '"One,Two,Three,Four"' and rules["A1"].allowBlank
    assert rules["A2"].formula1 == "$D$5:$F$5"
    assert rules["A3"].errorStyle == "stop" and rules["A3"].showErrorMessage
    assert rules["A3"].errorTitle == "Five" and rules["A3"].error == "The value must not be Five"
    assert rules["A3"].operator == "notEqual" and rules["A3"].formula1 == "5"
    assert rules["A4"].promptTitle == "Decimal" and rules["A4"].showInputMessage
    assert (rules["A4"].formula1, rules["A4"].formula2) == ("1.5", "7")
    assert rules["A5"].type == "textLength" and rules["A5"].formula1 == "15"
    assert rules["A6"].type == "date" and rules["A6"].operator == "lessThan"
    assert float(rules["A6"].formula1) == (datetime(2016, 1, 1) - windows.epoch).days
    assert load_workbook(str(incoming) + ".selected.xlsx")["Original"]["A1"].value == 17
    inset_file = str(incoming) + ".inset.xlsx"
    inset_book = load_workbook(inset_file)
    assert inset_book.active["A1"].comment.text == "Review"
    assert inset_book.active["B1"].comment.text == "OneTwo"
    inset_book.close()
    with ZipFile(inset_file) as drawing_file:
        drawing = ET.fromstring(drawing_file.read("xl/drawings/vmlDrawing1.vml"))
        shape = drawing.find("{*}shape")
        assert shape.get("{urn:schemas-microsoft-com:office:office}insetmode") == "auto"
        assert shape.find("{*}textbox").get("inset") == "2.1mm,3.2mm,4.3mm,5.4mm"
        boxed_shape = drawing.findall("{*}shape")[1]
        assert boxed_shape.get("{urn:schemas-microsoft-com:office:office}insetmode") == "custom"
        assert boxed_shape.find("{*}textbox").get("inset") == "1mm,2mm,3mm,4mm"
    notes = windows["Notes"]
    assert notes["A1"].comment.text == "Hello, ExcelJS!"
    assert notes["B1"].value is None
    assert notes["B1"].comment.text == "This is a colorful text with in-cell format"
    assert notes["A2"].comment.text == notes["B2"].comment.text == "After edits"
    assert notes["C1"].value == "Keep" and notes["D1"].value is None
    for address in ("C1", "D1"):
        assert notes[address].comment.text == "" and notes[address].comment.author == "Author"
    note_id = windows.sheetnames.index("Notes") + 1
    with ZipFile(str(csv_out) + ".windows.xlsx") as archive:
        assert windows["Merged date"]["B2"].value == datetime(2024, 2, 3)
        assert windows["Merged date"]["B2"].number_format == "mm-dd-yy"
        date_id = windows.sheetnames.index("Merged date") + 1
        date_xml = ET.fromstring(archive.read(f"xl/worksheets/sheet{date_id}.xml"))
        date_cells = date_xml.findall("{*}sheetData/{*}row/{*}c")
        assert len(date_cells) == 9 and all(cell.get("s") == date_cells[0].get("s") for cell in date_cells)
        assert all(cell.find("{*}v") is None for cell in date_cells[1:])
        active_id = windows.sheetnames.index("Active styles") + 1
        active_xml = ET.fromstring(archive.read(f"xl/worksheets/sheet{active_id}.xml"))
        active_cells = active_xml.findall("{*}sheetData/{*}row/{*}c")
        assert [cell.get("r") for cell in active_cells] == [f"{col}{row}" for row in range(2, 5) for col in "BCD"]
        assert all(cell.get("s") == active_cells[0].get("s") for cell in active_cells)
        released_id = windows.sheetnames.index("Released cells") + 1
        cleared_xml = ET.fromstring(archive.read(f"xl/worksheets/sheet{released_id}.xml"))
        released_rows = cleared_xml.findall("{*}sheetData/{*}row")
        assert [row.get("r") for row in released_rows] == ["1", "2"]
        assert released_rows[1].find("{*}c") is None
        comments = ET.fromstring(archive.read(f"xl/comments{note_id}.xml"))
        for address in ("C1", "D1"):
            empty = comments.find(f".//{{*}}comment[@ref='{address}']/{{*}}text")
            assert empty is not None and len(empty) == 0
        rich = comments.find(".//{*}comment[@ref='B1']")
        assert len(rich.findall(".//{*}r")) == 8
        assert rich.find(".//{*}color[@rgb='FFFF6600']") is not None
        drawing = ET.fromstring(archive.read(f"xl/drawings/vmlDrawing{note_id}.vml"))
        for address in ["A2", "B2"]:
            edited_note = comments.find(f".//{{*}}comment[@ref='{address}']")
            assert edited_note.find(".//{*}color[@rgb='FF118855']") is not None
        for shared in drawing.findall("{*}shape")[-2:]:
            assert shared.find("{*}textbox").get("inset") == "1mm,8mm,3mm,4mm"
            assert shared.find("{*}ClientData").findtext("{*}Locked") == "False"
            assert shared.find("{*}ClientData").findtext("{*}Anchor") == "1, 34, 2, 9, 4, 51, 8, 4"
        shape = drawing.findall("{*}shape")[1]
        assert shape.find("{*}textbox").get("inset") == "2.5mm,2.5mm,3.5mm,3.5mm"
        data = shape.find("{*}ClientData")
        assert (data.findtext("{*}Row"), data.findtext("{*}Column")) == ("0", "1")
        assert data.findtext("{*}Locked") == data.findtext("{*}LockText") == "False"
        assert data.find("{*}MoveWithCells") is None and data.find("{*}SizeWithCells") is None
    intersection = windows["Column defaults"]["C1"]
    assert intersection.value is None
    assert intersection.font.italic and not intersection.font.bold
    assert intersection.number_format == "0.00"
    assert windows["Column defaults"]["A1"].font.bold
    assert windows["Delayed totals"]["B3"].value == "=SUBTOTAL(109,Delayed[Qty])"
    assert windows["Delayed totals"]["C3"].value == "=SUBTOTAL(104,Delayed[Price])"
    leading_totals = windows["Leading totals"]
    assert [cell.value for cell in leading_totals[3]] == ["Total", None, "=SUBTOTAL(109,Leading[Amount])"]
    assert [field.totalsRowLabel for field in leading_totals.tables["Leading"].tableColumns] == ["Total", None, None]
    summary = windows["Table totals"]
    columns = summary.tables["Stats"].tableColumns
    assert summary["A5"].value == "Total" and summary["B5"].value is None
    assert columns[0].totalsRowLabel == "Total"
    assert [col.totalsRowFunction for col in columns[2:]] == [
        "average", "countNums", "count", "max", "min", "stdDev", "var", "sum", "custom"
    ]
    assert columns[-1].totalsRowFormula.text == "SUM(J2:J4)>0"
    assert summary["K5"].value == "=SUM(J2:J4)>0"
    for i, code in enumerate([101, 102, 103, 104, 105, 107, 110, 109], start=3):
        assert summary.cell(5, i).value == f"=SUBTOTAL({code},Stats[{columns[i - 1].name}])"
    tabular = windows["Table examples"]
    assert tabular["H2"].value == 42 and tabular["H3"].value == "=H2*2"
    assert tabular.tables["Stock"].displayName == "StockLabel"
    filters = tabular.tables["Stock"].autoFilter.filterColumn
    assert [(col.colId, col.hiddenButton) for col in filters] == [(0, False), (1, False)]
    appearance = tabular.tables["Stock"].tableStyleInfo
    assert appearance.name == "TableStyleLight3" and appearance.showFirstColumn and appearance.showLastColumn
    assert appearance.showRowStripes and appearance.showColumnStripes
    assert "Current" not in tabular.tables
    revised = tabular.tables["Revised"]
    assert revised.ref == "J1:L2" and revised.displayName == "Revised"
    assert [col.name for col in revised.tableColumns] == ["Item", "Type", "Quantity"]
    assert [cell.value for cell in tabular["J2:L2"][0]] == ["Paper", "Box", 3]
    report = tabular.tables["MyTable"]
    assert report.ref == "D4:E8" and report.autoFilter.ref == "D4:E7"
    assert report.tableStyleInfo.name == "TableStyleDark3" and report.tableStyleInfo.showRowStripes
    assert [col.name for col in report.tableColumns] == ["Date", "Code"]
    assert report.tableColumns[1].totalsRowFunction == "custom"
    assert report.tableColumns[1].totalsRowFormula.text == "ROW()"
    assert tabular["A1"].value is None and tabular["B5"].value is None
    assert tabular["D5"].value == datetime(2019, 7, 20)
    assert tabular["E5"].value == 70.1 and tabular["E5"].alignment.horizontal == "right"
    assert tabular["D8"].value == "Totals:" and tabular["E8"].value == "=ROW()"
    for row in range(4, 9):
        cell = tabular.cell(row, 5)
        assert cell.number_format == "0.00"
        assert cell.font.name == "Comic Sans MS" and cell.font.bold
        assert cell.font.italic and cell.font.color.rgb == "FF118855"
    cached = load_workbook(str(csv_out) + ".windows.xlsx", data_only=True)
    assert [c.value for c in cached["Table totals"][5][2:10]] == [0, 3, 3, 2, -2, 2, 4, 0]
    assert cached["Delayed totals"]["B3"].value == 0
    assert cached["Delayed totals"]["C3"].value == 12
    assert cached["Leading totals"]["C3"].value == 12
    assert cached["Table totals"]["K5"].value is False
    assert cached["Table examples"]["E8"].value == 10
    assert cached["Table examples"]["H3"].value == 84
    cached.close()
    defaults = windows["Defaults"]
    assert defaults["A1"].number_format == "0.00%"
    assert defaults["B2"].font.name == "Comic Sans MS" and defaults["B2"].font.u == "double"
    assert defaults["B3"].font.name == "Arial Black"
    assert defaults["C3"].number_format == '"£"#,##0.00;[Red]-"£"#,##0.00'
    assert windows["Numbers"]["A1"].number_format == "# ?/?"
    assert windows["Numbers"]["B1"].number_format == "0.00%"
    assert windows["Fonts"]["A2"].font.color.rgb == "FF00FF00"
    assert windows["Fonts"]["A3"].font.sz == 20
    superscript = windows["Fonts"]["A4"].font
    assert superscript.vertAlign == "superscript" and superscript.name is None and superscript.sz is None
    aligned = windows["Alignment"]
    assert aligned["B1"].alignment.vertical == "center"
    assert aligned["D1"].alignment.wrap_text and aligned["E1"].alignment.indent == 1
    assert [aligned.cell(1, i).alignment.text_rotation for i in (6, 7, 8)] == [30, 135, 255]
    assert windows["Edits"]["B2"].font.name == "Row"
    assert windows["Edits"]["B2"].number_format == "0.000"
    assert windows["Edits"]["B3"].font.name == "Column"
    for suffix in (".windows.xlsx", ".decorated.xlsx"):
        decorated = load_workbook(str(csv_out) + suffix, rich_text=True)
        for name in ("Decorated", "Blank styles"):
            sheet = decorated[name]
            assert sheet["A1"].border.top.style == "thin"
            assert not sheet["A1"].protection.locked and sheet["A1"].protection.hidden
            assert sheet["A2"].fill.patternType == "darkTrellis"
            assert sheet["A2"].fill.bgColor.rgb == "FF0000FF"
            assert sheet["A3"].border.right.color.rgb == "FF00FF00"
            assert sheet["A3"].fill.fgColor.rgb == "FFF08080"
            assert sheet["A4"].fill.type == "linear" and sheet["A4"].fill.degree == 0
            assert [stop.position for stop in sheet["A4"].fill.stop] == [0, 0.5, 1]
            assert sheet["A5"].fill.type == "path" and sheet["A5"].fill.left == 0.5
            assert sheet["A5"].border.diagonalUp and sheet["A5"].border.diagonalDown
            assert sheet["A5"].border.diagonal.color.rgb == "FFFF0000"
        rich = decorated["Rich values"]
        assert str(rich["A1"].value) == "This is a colorful text with in-cell format"
        assert len(rich["A1"].value) == 8 and rich["A1"].value[-1].font.b
        assert str(rich["A2"].value) == "This is italic" and rich["A2"].value[-1].font.i
        decorated.close()
    grouped = windows["Grouping"]
    assert grouped.sheet_properties.outlinePr.summaryBelow is False
    assert grouped.sheet_properties.outlinePr.summaryRight is False
    assert grouped.sheet_format.outlineLevelCol == 2 and grouped.sheet_format.outlineLevelRow == 1
    assert grouped.column_dimensions["C"].outlineLevel == 1 and not grouped.column_dimensions["C"].collapsed
    assert grouped.row_dimensions[3].outlineLevel == 1 and grouped.row_dimensions[3].collapsed
    rule = grouped.conditional_formatting["A1:E7"][0]
    assert rule.priority == 1 and rule.formula == ["MOD(ROW()+COLUMN(),2)=0"]
    assert rule.dxf.fill.bgColor.rgb == "FF00FF00"
    limits = windows["Priorities"]
    flags = {str(rule.sqref): (rule.type, rule.formula1)
             for rule in limits.data_validations.dataValidation}
    assert flags == {"D2": ("custom", "false"), "D3": ("list", "true")}
    assert {str(group.sqref) for group in limits.conditional_formatting} == {"B2", "C2"}
    assert [r.priority for r in limits.conditional_formatting["B2"]] == [2147483647, 2, 1]
    assert [r.formula for r in limits.conditional_formatting["C2"]] == [
        ["false"], ["true"], ["false", "true"]
    ]
    assert limits.sheet_properties.outlinePr.summaryBelow is True
    assert limits.sheet_properties.outlinePr.summaryRight is False
    # openpyxl exposes restrictions. The public ExcelJS options allow actions.
    for name in ("Permissions", "Permission defaults", "No password"):
        permissions = windows[name].protection
        assert permissions.sheet
        for key in ("objects", "scenarios", "selectLockedCells", "selectUnlockedCells"):
            assert getattr(permissions, key) == (name == "Permissions"), key
        for key in ("formatCells", "formatRows", "formatColumns", "insertRows", "insertColumns",
                    "insertHyperlinks", "deleteColumns", "deleteRows", "sort", "autoFilter", "pivotTables"):
            assert getattr(permissions, key) == (name != "Permissions"), key
        assert permissions.spinCount == (None if name == "No password" else 5)
    assert not windows["Removed"].protection.sheet
    for value_book in (windows, load_workbook(str(csv_out) + ".values.xlsx")):
        values = value_book["Values"]
        assert values["A1"].value is None
        assert values["A2"].value == 5 and values["A3"].value == 3.14159
        assert values["A4"].value == "Hello, World!"
        assert values["A5"].value == datetime(2017, 3, 15).astimezone().astimezone(timezone.utc).replace(tzinfo=None)
        assert values["A6"].hyperlink.target == "http://www.mylink.com"
        assert values["A6"].hyperlink.tooltip == "www.mylink.com"
        assert values["A7"].hyperlink.target == "#'Sheet2'!A1"
        assert values["A8"].hyperlink.target == "#Item.Price"
        for ref, expected_link in (("A11", "#Sheet2!Item.Price"), ("A12", "#'Sheet2'!東京_円")):
            assert values[ref].hyperlink.target == values[ref].hyperlink.location == expected_link
        assert list(value_book.defined_names["Item.Price"].destinations) == [("Sheet2", "$A$1")]
        assert values["A9"].value is True and values["A10"].value is False
        assert [values[f"B{i}"].value for i in range(1, 8)] == [
            "#N/A", "#VALUE!", "#REF!", "#NAME?", "#DIV/0!", "#NULL!", "#NUM!"
        ]
        assert all(values[f"B{i}"].data_type == "e" for i in range(1, 8))
        assert values["C1"].hyperlink.tooltip == "Line 1\nLine 2\tValue\rEnd"
        if value_book is not windows:
            value_book.close()
    windows.close()
    for suffix in (".formulas.xlsx", ".stream-formulas.xlsx"):
        expressions = load_workbook(str(csv_out) + suffix)
        assert expressions["Sum"]["A3"].value == "=A1+A2"
        assert expressions["Function"]["A3"].value == "=SUM(A1,A2)"
        assert expressions["Manual"]["B2"].value == "=B1"
        assert expressions["Types"]["B3"].value == "=B1"
        assert expressions["Flat"]["A10"].value == "=A9+1"
        assert expressions["Callback"]["A100"].value == "=A99+1"
        for name in ("Array", "Filled"):
            formula = expressions[name]["A2"].value
            assert formula.text == "=A1" and formula.ref == "A2:B3"
        assert expressions["Array"]["B3"].value is None
        assert expressions["Filled"]["B3"].value == 1
        expressions.close()
        cached = load_workbook(str(csv_out) + suffix, data_only=True)
        assert cached["Sum"]["A3"].value == cached["Function"]["A3"].value == 7
        assert cached["Manual"]["B2"].value == cached["Array"]["A2"].value == 10
        assert cached["Flat"]["A10"].value == 10
        assert cached["Callback"]["A100"].value == 100
        assert cached["Filled"]["A2"].value == 1
        cached.close()
    piped = load_workbook(str(csv_out) + ".piped.xlsx")
    assert list(piped["Rows"].values) == [(i, "Repeated", f"Detail {i}") for i in range(1, 4)]
    assert piped["Rows"]["B2"].font.bold
    assert str(piped["Merged"].merged_cells) == "A1:B2"
    assert piped["Merged"]["A1"].value == "I am merged"
    assert piped["Merged"]["C2"].value == "Neither am I"
    assert piped["Pending"]["A1"].value == "Last"
    assert piped["Implicit styles"]["B2"].font.italic
    assert str(piped["Implicit styles"].merged_cells) == "B2:D4"
    implicit_id = piped.sheetnames.index("Implicit styles") + 1
    with ZipFile(str(csv_out) + ".piped.xlsx") as archive:
        xml = ET.fromstring(archive.read(f"xl/worksheets/sheet{implicit_id}.xml"))
        cells = xml.findall("{*}sheetData/{*}row/{*}c")
        assert [cell.get("r") for cell in cells] == [f"{col}{row}" for row in range(2, 5) for col in "BCD"]
        assert all(cell.get("s") == cells[0].get("s") for cell in cells)
    piped.close()
    observed = load_workbook(str(csv_out) + ".observed.xlsx")
    assert list(observed["Observed"].values) == [("Report", 7)]
    observed.close()
    for suffix in (".table-dxf.xlsx", ".table-dxf-edit.xlsx"):
        dxf_book = load_workbook(str(csv_out) + suffix)
        assert list(dxf_book["Records"].values) == [
            (0, "first", False), (2, "middle", None), (1, "tail", None)
        ]
        arrays = dxf_book["Arrays"]
        assert arrays.tables["FromFile"].ref == "D1:F4"
        assert arrays["A2"].value == 7 and arrays["A3"].value is False
        assert arrays["B4"].value == "tail" and arrays["E2"].value is False
        assert arrays["F3"].value == "tail" and arrays["D4"].value == 7
        sparse_sheet = dxf_book["Sparse"]
        assert sparse_sheet.tables["SparseItems"].ref == "A1:C7"
        assert sparse_sheet["A6"].value == "short" and sparse_sheet["A7"].value is None
        for ref in ("B2", "B5", "B6", "B7"):
            assert sparse_sheet[ref].value == 42 and sparse_sheet[ref].font.italic
            assert not sparse_sheet[ref].font.bold
        for ref in ("B3", "B4"):
            assert sparse_sheet[ref].value is None and sparse_sheet[ref].font.bold
            assert not sparse_sheet[ref].font.italic
        grid = dxf_book["Table styles"]
        field = grid.tables["Sales"].tableColumns[1]
        assert field.name == "Qty" and field.dataDxfId == 0
        differential = dxf_book._differential_styles.styles[field.dataDxfId]
        assert differential.font.bold and differential.numFmt.formatCode == "0.00"
        if suffix == ".table-dxf.xlsx":
            assert grid["C3"].font.italic and grid["C3"].number_format == "0.000"
        else:
            assert grid["C4"].value == 7 and grid["C4"].font.bold
            assert grid["C3"].number_format == grid["C4"].number_format == "0.00"
        dxf_book.close()
    live_dxf = load_workbook(str(csv_out) + ".table-dxf-live.xlsx")
    grid = live_dxf["Table styles"]
    field = grid.tables["Sales"].tableColumns[1]
    differential = live_dxf._differential_styles.styles[field.dataDxfId]
    assert differential.font.italic and differential.numFmt.formatCode == "0.0000"
    assert grid["C4"].font.bold and grid["C4"].number_format == "0.00"
    live_dxf.close()
    copies = load_workbook(str(csv_out) + ".copies.xlsx")
    assert copies.properties.creator == "Unknown" and copies.properties.lastModifiedBy == "Unknown"
    assert str(copies.active.merged_cells) == "B2:C3"
    assert copies.active["B2"].value == "through follower"
    for address in ("B4", "C4", "B5", "C5"):
        cell = copies.active[address]
        assert cell.value == "李, Ada" and cell.font.bold
    for key in ('A1', 'C1', 'D1', 'C4', 'A5'):
        assert copies['Callbacks'][key].value == 'visited ' + key
    for key in ('H1', 'A6'):
        assert copies['Callbacks'][key].value == key
    default_copies = copies['Default copies']
    assert [cell.value for cell in default_copies['A']] == ['One','One','One','Three','Four']
    assert all(default_copies.row_dimensions[i].height == 42 and default_copies.cell(i,1).font.bold for i in (1,2,3))
    duplicates = copies['Duplicated']['A']
    assert [c.value for c in duplicates] == [1, 2, 1]
    assert [c.font.sz for c in duplicates] == [18, 18, 13]
    assert [c.number_format for c in duplicates] == ['0.00', '0.00', 'General']
    replaced = copies['Replacements']
    assert [replaced[addr].value for addr in ('A1','B1','A4')] == ['column','row','local']
    assert str(replaced.merged_cells) == 'C4:D5' and replaced['C4'].value == 'Anchor'
    assert replaced.tables['Merchandise'].ref == 'F4:G5' and replaced['G5'].value == 42
    assert replaced['I4'].value == '=G5*2' and replaced['J5'].value == '=H6*2'
    table_deletion = copies['Removed tables']
    assert list(table_deletion.tables) == ['Survivor']
    assert table_deletion.tables['Survivor'].ref == 'C3:D6'
    assert table_deletion.tables['Survivor'].autoFilter.ref == 'C3:D5'
    assert table_deletion['D4'].value == 2 and table_deletion['D5'].value == 4
    assert table_deletion['D6'].value == '=SUBTOTAL(109,Survivor[Amount])'
    groups = copies['Moved formulas']
    assert groups['D4'].value == '=A1+$B$2' and groups['E5'].value == '=B2+$B$2'
    assert groups['G4'].value.ref == 'G4:H5' and groups['G4'].value.text == '=A1:B2*2'
    cached_groups = load_workbook(str(csv_out) + ".copies.xlsx", data_only=True)
    assert [cached_groups['Moved formulas'][addr].value for addr in ('D4','E5','G4','H5')] == [1,4,2,8]
    for version in (copies, cached_groups):
        cleared = version['Removed formulas']
        assert all(cleared[addr].value is None for addr in ('C3','D3','C4','D4','H3','I4'))
        assert cleared['E3'].value == 55
    assert copies['Removed formulas']['F3'].value == '=A1+2'
    assert copies['Removed formulas']['G4'].value == '=B2+2'
    assert [cached_groups['Removed formulas'][addr].value for addr in ('F3','G3','F4','G4')] == [6,7,8,9]
    direct_groups = copies['Direct groups']
    assert {str(r) for r in direct_groups.merged_cells.ranges} == {'C2:D2','F3:F4','H5:I6'}
    for address in ('C2','F3','H5'):
        assert direct_groups[address].value == address and direct_groups[address].font.italic
    assert direct_groups['D8'].value == 'keep' and direct_groups['E8'].value is None
    linked_copies = copies['Copied links']
    assert not linked_copies.merged_cells.ranges
    assert linked_copies['C2'].value == 'title' and linked_copies['A6'].value == 'after'
    for n in (3,4,5):
        expected = None if n == 3 else 'title'
        assert linked_copies[f'E{n}'].value == expected and linked_copies[f'E{n}'].font.bold
        assert linked_copies[f'G{n}'].value == expected and linked_copies[f'G{n}'].font.italic
        assert not linked_copies[f'G{n}'].font.bold
    tail = copies['Shared tail']
    assert tail['A7'].value == 'after'
    for n in (4,5,6):
        assert [tail[f'{c}{n}'].value for c in 'CDE'] == [f'={c}{n-2}+$B$2' for c in 'ABC']
        assert tail[f'E{n}'].font.bold
        assert tail[f'I{n}'].value == f'=G{n-2}+1' and tail[f'G{n}'].value is None
        cached = cached_groups['Shared tail']
        assert cached[f'C{n}'].value == 0 and cached[f'D{n}'].value is False
        assert cached[f'E{n}'].value == 6 and cached[f'I{n}'].value == 13
    grouped_copies = copies['Copied formulas']
    assert grouped_copies['A6'].value == 'after'
    for n in (3,4,5):
        assert [grouped_copies[f'{c}{n}'].value for c in 'CDE'] == ['=A1+1','=B1+1','=C1+1']
        assert grouped_copies[f'D{n}'].font.bold
        assert grouped_copies[f'G{n}'].value.ref == f'G{n}:I{n}'
        assert grouped_copies[f'G{n}'].value.text == '=A1:C1*2'
        assert [cached_groups['Copied formulas'][f'{c}{n}'].value for c in 'CDEGHI'] == [2,3,4,2,4,6]
    cached_groups.close()
    moves = copies['Moves']
    assert moves['B4'].value == 123 and moves['B4'].font.sz == 18
    assert moves['B4'].number_format == '0.000'
    assert moves.column_dimensions['B'].alignment.vertical == 'top'
    shifted = copies['Shifted']
    assert str(shifted.merged_cells) == 'B4:C5'
    assert shifted['B4'].value == 'edited' and shifted['B4'].font.bold
    assert (shifted['B2'].value, shifted['B3'].value) == ('first', 'second')
    corners = copies['Corners']
    assert {str(area) for area in corners.merged_cells.ranges} == {'A3:C5', 'B8:D10'}
    assert corners['A3'].value == 'Top left' and corners['B8'].value == 'Crossed'
    horizontal = copies['Horizontal']
    assert str(horizontal.merged_cells) == 'C3:E3'
    assert horizontal['C3'].value == 'Title' and horizontal['C3'].font.bold
    assert horizontal['C3'].comment.text == 'note'
    assert horizontal['F3'].value == 'last' and horizontal['D4'].value == 'other'
    removed = copies['Removed']
    assert str(removed.merged_cells) == 'E3:F4'
    assert removed['E3'].value == 'retained'
    assert removed['C3'].value == 'independent' and removed['D4'].value == 42
    sideways = copies['Sideways']
    assert str(sideways.merged_cells) == 'D4:F5'
    assert sideways['D4'].value == 'Revised' and sideways['D4'].font.italic
    assert [sideways[addr].value for addr in ('A1','B1','C1')] == ['first','second','third']
    net = copies['Net change']
    assert str(net.merged_cells) == 'C3:D4'
    assert net['C3'].value == 'Revised' and net['C3'].font.bold
    assert (net['A1'].value, net['A2'].value) == ('new', 'second')
    copies.close()
    with csv_out.open(encoding="utf-8", newline="") as stream:
        assert list(csv.reader(stream)) == records
    with warnings.catch_warnings():
        # openpyxl discards x14 detail. Verify the standard fallback separately.
        warnings.filterwarnings("ignore", message="(Conditional Formatting|Unknown) extension is not supported.*")
        visuals = load_workbook(str(outgoing) + ".visual.xlsx")
        restored = load_workbook(str(outgoing) + ".bar.xlsx")
    restored_rule, = restored.active.conditional_formatting["A1:A10"]
    assert restored_rule.dataBar.color.rgb == "FF00DD66"
    assert [(stop.type, stop.val) for stop in restored_rule.dataBar.cfvo] == [("num", 0), ("num", 80)]
    restored.close()
    scale, icons, bar = visuals.active.conditional_formatting["B2:B9"]
    assert scale.colorScale.color[1].rgb == "FFFFFFFF"
    assert icons.iconSet.reverse and icons.iconSet.iconSet == "3Arrows"
    assert bar.dataBar.color.rgb == "FF112233" and not bar.dataBar.showValue
    assert bar.dataBar.minLength == 7 and bar.dataBar.maxLength == 90
    lights, gradient = visuals.active.conditional_formatting["C2:C9"]
    assert lights.iconSet.iconSet == "3TrafficLights1" and lights.iconSet.showValue is False
    assert [v.val for v in lights.iconSet.cfvo] == [0, 33, 67]
    assert [(v.type, v.val) for v in gradient.colorScale.cfvo] == [
        ("num", 0), ("percentile", 50), ("formula", "MAX(C2:C9)"),
    ]
    mid = gradient.colorScale.color[1]
    assert mid.theme == 3 and mid.tint == 0.25
    # The openpyxl-facing standard dataBar remains the original fallback.
    visuals.close()
    with ZipFile(str(outgoing) + ".visual.xlsx") as archive:
        sheet_xml = ET.fromstring(archive.read("xl/worksheets/sheet1.xml"))
    ns = {
        "s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
        "x14": "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main",
        "xm": "http://schemas.microsoft.com/office/excel/2006/main",
    }
    standard = sheet_xml.find("s:conditionalFormatting", ns)
    link = standard.findtext("s:cfRule[@type='dataBar']/s:extLst/s:ext/x14:id", namespaces=ns)
    extended = sheet_xml.find(".//x14:conditionalFormatting", ns)
    assert extended.findtext("xm:sqref", namespaces=ns) == standard.attrib["sqref"] == "B2:B9"
    custom = extended.find("x14:cfRule[@type='iconSet']/x14:iconSet", ns)
    assert custom.attrib["custom"] == "1"
    assert [(item.get("iconSet"), item.get("iconId")) for item in custom.findall("x14:cfIcon", ns)] == [
        ("3Arrows", "2"), ("NoIcons", "1"), ("5Boxes", "4"),
    ]
    extended_rule = extended.find("x14:cfRule[@type='dataBar']", ns)
    assert link and link == extended_rule.attrib["id"]
    extended_bar = extended_rule.find("x14:dataBar", ns)
    assert extended_bar.attrib["gradient"] == "0" and extended_bar.attrib["border"] == "1"
    assert extended_bar.attrib["negativeBarColorSameAsPositive"] == "0"
    assert extended_bar.attrib["negativeBarBorderColorSameAsPositive"] == "0"
    assert [(node.tag, node.get("rgb")) for node in extended_bar[2:]] == [
        ("{" + ns["x14"] + "}" + name, color) for name, color in [
            ("borderColor", "FF223344"), ("negativeFillColor", "FF334455"),
            ("negativeBorderColor", "FF445566"), ("axisColor", "FF556677"),
        ]
    ]
    roundtrip = load_workbook(outgoing)
    assert roundtrip["Sheet"].sheet_format.defaultRowHeight == 16.5
    assert roundtrip["Sheet"].sheet_format.defaultColWidth == 12.25
    with ZipFile(outgoing) as archive:
        sheet = ET.fromstring(archive.read("xl/worksheets/sheet1.xml"))
        fmt = sheet.find("{*}sheetFormatPr")
        assert fmt.attrib["{http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac}dyDescent"] == "0"
    assert b"EA0234" in roundtrip.loaded_theme
    theme_root = ET.fromstring(roundtrip.loaded_theme)
    drawing_ns = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
    extensions = theme_root.findall(f'{drawing_ns}extLst/{drawing_ns}ext')
    assert len(extensions) == 1 and extensions[0].attrib == {'uri': family_uri}
    family = extensions[0].find(f'{{{family_ns}}}themeFamily')
    assert family is not None and family.attrib == {'name': 'River & Sky', 'id': family_id, 'vid': variant_id}
    rules = roundtrip["Grid"].conditional_formatting["B2:C5"]
    assert rules[0].formula == ["1", "12"] and rules[0].dxf.font.bold and rules[0].dxf.font.italic
    assert rules[0].dxf.fill.bgColor.rgb == "FFEEEEDD"
    assert rules[1].formula == ["FLOOR(B2,1)=TODAY()"]
    assert rules[2].bottom and rules[2].rank == 3
    assert rules[3].percent and rules[3].rank == 25
    assert rules[4].aboveAverage is True and rules[5].aboveAverage is False
    assert rules[6].text == 'say "yes" & go'
    assert rules[6].formula == ['NOT(ISERROR(SEARCH("say ""yes"" & go",B2)))']
    assert rules[7].type == 'notContainsBlanks' and rules[7].formula == ['LEN(TRIM(B2))>0']
    assert rules[8].timePeriod == 'tomorrow' and rules[8].formula == ['B2>DATE(2024,1,1)']
    assert roundtrip.defined_names["ArchivedUnits"].attr_text == "SUM(ArchiveList[[#Data],[Units]])"
    assert roundtrip["Archive"].tables["ArchiveList"].ref == "B2:C4"
    assert roundtrip["Archive"].tables["ArchiveList"].autoFilter.ref == "B2:C4"
    assert roundtrip["Archive"]["B2"].value == "Name"
    assert roundtrip["Archive"]["B4"].value == "Ink"
    assert roundtrip["Archive"]["C4"].value == 4
    totals = roundtrip["Grid"].tables["Totals"]
    assert totals.ref == "E2:F5" and totals.autoFilter.ref == "E2:F4"
    assert totals.tableStyleInfo.showRowStripes and totals.tableStyleInfo.name == "TableStyleDark2"
    assert not totals.autoFilter.filterColumn[1].hiddenButton
    assert totals.tableColumns[1].totalsRowFunction == "sum"
    assert roundtrip["Grid"]["F5"].value == "=SUBTOTAL(109,Totals[Quantity])"
    protection = roundtrip["Grid"].protection
    assert protection.sheet and protection.selectLockedCells and not protection.sort
    assert protection.spinCount == 5 and protection.algorithmName == "SHA-512"
    header = roundtrip["Grid"]["A1"]
    assert header.font.strike and header.font.outline and header.font.u == "double"
    assert header.font.color.theme == 4 and header.font.color.tint == -0.25
    assert header.alignment.readingOrder == 2 and header.alignment.textRotation == 135
    assert header.protection.hidden and not header.protection.locked
    assert header.border.diagonalUp and header.border.diagonalDown
    assert header.border.diagonal.style == "dashed" and header.border.diagonal.color.indexed == 3
    assert header.fill.type == "path" and header.fill.left == header.fill.right == 0.15
    assert header.fill.stop[1].color.theme == 3
    assert roundtrip["Grid"]["C4"].value == 4
    assert roundtrip["Grid"]["C4"].number_format == "0.00"
    assert roundtrip["Grid"].row_dimensions[4].height == 30
    assert list(roundtrip.defined_names["MovedQuantity"].destinations) == [("Grid", "$C$3")]
    assert "I5:J5" in roundtrip.active.merged_cells
    assert roundtrip.active["I5"].value == "Merged"
    assert roundtrip.active["J3"].value == "=B2+$A2+B$1+$A$1"
    assert roundtrip.active["M4"].value == "=SUM(A1:B2!C3,$A:B,$1:2)"
    assert roundtrip.active["N5"].value == "=SUM(A1:B2!D4,$A:C,$1:3)"
    assert roundtrip.active["O4"].value == "=SUM(Costs[Cost '] Q1],C1)"
    assert roundtrip.active["P5"].value == "=SUM(Costs[Cost '] Q1],D2)"
    assert roundtrip.active["R5"].value == "=SUM(A : B,$D: E,1 :3,$5 : 7,B2 : C3,D:E 3:4)"
    assert roundtrip.active["V5"].value == "=SUM(𐐀A1,A1𐐀,A1́,éA1,B2)"
    assert roundtrip.active["Y5"].value == "=SUM([1]A1!C3,[2]A1:B2!D4,'[Book.xlsx]Q1 2025'!C3)"
    for col, name in zip("ABCD", ["𐐀A1", "A1𐐀", "A1́", "éA1"]):
        assert list(roundtrip.defined_names[name].destinations) == [("Sheet", f"${col}$10")]
    assert roundtrip.active["K2"].value.ref == "K2:L3"
    assert roundtrip.active["K2"].value.text == "=A1:B2*2"
    assert roundtrip.active.row_dimensions[4].hidden
    assert roundtrip.active.row_dimensions[3].outlineLevel == 0
    assert roundtrip.active.row_dimensions[4].outlineLevel == 1
    assert roundtrip.active.column_dimensions["F"].hidden
    assert roundtrip.active.column_dimensions["F"].outlineLevel == 2
    assert roundtrip.active.column_dimensions["F"].number_format == "0.00%"
    assert roundtrip.active.sheet_properties.tabColor.rgb == "FF123456"
    assert list(roundtrip.defined_names["Items"].destinations) == [("Sheet", "$A$1:$B$3")]
    assert list(roundtrip.defined_names["TaxRate"].destinations) == [("Sheet", "$G$3")]
    assert roundtrip.properties.title == "From openpyxl"
    assert roundtrip.properties.language == "th-TH"
    assert roundtrip.properties.revision == "42"
    assert roundtrip.properties.contentStatus == "Waiting & reviewed"
    assert roundtrip.properties.creator == "ExcelTS"
    assert roundtrip["Archive"].sheet_state == "veryHidden"
    assert roundtrip.views[0].windowWidth == 12000 and roundtrip.views[0].yWindow == 150
    assert roundtrip.calculation.fullCalcOnLoad is False
    assert list(roundtrip.active.values)[0][:4] == ("inline 李", False, datetime(2024, 2, 29, 12, 34, 56), "=1+1")
    assert roundtrip.active["B2"].value == "edited"
    assert roundtrip.active["B2"].comment.text == "Edited note"
    assert roundtrip.active["B2"].comment.author == "Sample Author"
    assert roundtrip.active["E5"].value is None and roundtrip.active["E5"].comment.text == "Blank cell note"
    assert roundtrip.active["E6"].comment.text == "Bold normal"
    assert roundtrip.active["X2"].value == ""
    assert roundtrip.active["X2"].number_format == "0.00"
    assert roundtrip.active["X2"].hyperlink.target == "https://example.org/blank"
    assert roundtrip.active["X2"].hyperlink.tooltip == "Blank"
    assert roundtrip.active["A2"].hyperlink.target == "https://example.org"
    for address, label in linked_values:
        linked = roundtrip.active[address]
        if address == "V2":
            assert linked.value == "See & read"
        else:
            assert linked.value == label and type(linked.value) is type(label), (address, label, linked.value, linked.data_type)
        assert linked.hyperlink.target == "https://example.org/" + address
        assert linked.hyperlink.tooltip == "Label " + address
    assert roundtrip.active["C2"].hyperlink.location == "#'Archive'!A1"
    assert roundtrip.active["D2"].hyperlink.location == "#Items"
    assert roundtrip.active["D2"].hyperlink.target == "#Items"
    assert roundtrip.active["E2"].hyperlink.target == roundtrip.active["E2"].hyperlink.location == "#'Archive'!Item.Price"
    assert roundtrip.active["F2"].hyperlink.target == roundtrip.active["F2"].hyperlink.location == "#'Archive'!$C:$E"
    assert roundtrip.active["G2"].hyperlink.target == roundtrip.active["G2"].hyperlink.location == "#1:3"
    assert roundtrip.active["C2"].hyperlink.target == "#'Archive'!A1"
    assert roundtrip.active.freeze_panes == "B2"
    assert roundtrip.active.auto_filter.ref == "A1:D2"
    assert str(roundtrip.active.print_area).endswith("!$A$1:$D$12")
    assert roundtrip.active.print_title_rows == "$1:$2"
    assert roundtrip.active.print_title_cols == "$A:$B"
    assert roundtrip.active.page_setup.orientation == "landscape"
    assert str(roundtrip.active.page_setup.paperSize) == "9"
    assert roundtrip.active.row_breaks.brk[0].id == 4
    assert roundtrip.active.row_breaks.brk[0].max == 11
    rules = roundtrip.active.data_validations.dataValidation
    assert len(rules) == 7
    validations = {str(rule.sqref): rule for rule in rules}
    for ref in ("D5:D10", "K5:M6", "O7"):
        assert validations[ref].formula1 == '"Yes,No"'
        assert validations[ref].prompt == "Select one"
    assert validations["E4"].formula2 == "9" and validations["E4"].prompt == "Up to nine"
    assert validations["G4"].prompt == "Optional"
    assert "I4" not in validations
    for ref in ["F5:F10", "G4", "H4"]:
        hint = validations[ref]
        assert hint.type is None and hint.formula1 is None and hint.formula2 is None
    hint = validations["F5:F10"]
    assert hint.showInputMessage and hint.promptTitle == "Hint" and hint.prompt == "Any <value>"
    assert roundtrip.active.oddHeader.center.text == "Orders"
    assert roundtrip.active.sheet_view.zoomScale == 130
    assert roundtrip.active["A3"].value == "Bold text"
    assert roundtrip.active["C3"].value == "=1/0"
    assert roundtrip.active["B3"].data_type == "e" and roundtrip.active["B3"].value == "#N/A"
    roundtrip.close()
    formatted = load_workbook(outgoing, rich_text=True, data_only=True)
    assert formatted.active["V2"].value[0].font.b is True
    assert formatted.active["U2"].data_type == "e"
    assert formatted.active["J3"].value == 4
    assert formatted.active["L3"].value == 8
    assert formatted.active["A3"].value[0].font.b
    assert formatted.active["A3"].value[0].font.color.rgb == "FF118855"
    assert formatted.active["C3"].value == "#DIV/0!"
    formatted.close()
    book = load_workbook(target)
    assert book.sheetnames == ['R&D "Q4"', "รายงาน"]
    sheet, second = book.worksheets
    assert [sheet.column_dimensions[key].width for key in "AB"] == [12, 30]
    assert [sheet[key].value for key in ("A1", "B1", "A2", "B2")] == [
        "ID", "Name", 1, " Ada & 李 <3 "
    ]
    assert [(cell.value, cell.data_type) for cell in sheet[3][:6]] == [
        (0, "n"), (False, "b"), ("", "s"), (None, "n"), (True, "b"), ("=1+1", "s")
    ]
    assert sheet["B6"].value == -12.5
    assert sheet["AA8"].value == "line 1\r\nline 2"
    assert list(second.values) == [("Name", "😄")]
    book.close()

    book = load_workbook(edited)
    assert book.sheetnames == ["Edited", "sheet1"]
    sheet = book.active
    assert [sheet.column_dimensions[key].width for key in "AB"] == [23, 14]
    assert sheet["A1"].value == "Edited name"
    assert [sheet[key].value for key in ("A2", "B2", "C2")] == ["Ada", 0, None]
    assert sheet["A5"].value is False and sheet["C5"].value == 5
    assert book["sheet1"]["A1"].value == "Last"
    book.close()

    for mode, year in [("true", 1904), ("false", 1899)]:
        with open(str(target) + mode, "rb") as stream:
            dates = load_workbook(stream)
            assert dates.epoch.year == year
            assert dates.active["A1"].value == datetime(2024, 2, 29, 12, 34, 56)
            assert dates.active["B1"].number_format == "0.00%"
            assert dates.active["C1"].number_format == '0.00 "kg"'
            dates.close()

    book = load_workbook(styled)
    orders = book["Orders"]
    assert orders.freeze_panes == "A5"
    assert "A1:E1" in orders.merged_cells
    assert orders["A1"].font.bold and orders["A1"].font.sz == 19
    assert orders["A1"].alignment.vertical == "center"
    assert orders["B4"].fill.fgColor.rgb == "FF087468"
    assert orders.row_dimensions[1].height == 42
    assert orders["E10"].value == "=SUM(E5:E9)"
    assert orders["A12"].hyperlink.target == "https://github.com/TheGU/excelts"
    book.close()
    cached = load_workbook(styled, data_only=True)
    assert cached.active["E10"].value == 641.75
    assert cached.active["C10"].value == 51
    cached.close()
    assert Path(str(target) + ".archive.xlsx").read_bytes() == Path(str(target) + ".stream.xlsx").read_bytes()
    with ZipFile(str(target) + ".stream.xlsx") as archive:
        assert Path(str(target) + ".sheet.xml").read_bytes() == archive.read("xl/worksheets/sheet1.xml")
        assert Path(str(target) + ".styles.xml").read_bytes() == archive.read("xl/styles.xml")
        assert archive.comment == "Report 梅".encode()
        assert {part.date_time for part in archive.infolist()} == {(2024, 7, 13, 12, 34, 56)}
        assert archive.testzip() is None
        assert b'count="2" uniqueCount="1"' in archive.read("xl/sharedStrings.xml")
        assert b' t="inlineStr"' in archive.read("xl/worksheets/sheet1.xml")
        labels_xml = archive.read("xl/worksheets/sheet2.xml")
        assert b' t="s"' in labels_xml and b' t="inlineStr"' in labels_xml
        assert b'unique<' not in archive.read("xl/sharedStrings.xml")
    # Inspect the appended stylesheet independently without modifying the source file.
    appended_path = str(target) + ".appended.xlsx"
    with ZipFile(str(target) + ".stream.xlsx") as source, ZipFile(appended_path, "w") as updated:
        for name in source.namelist():
            data = Path(str(target) + ".appended.xml").read_bytes() if name == "xl/styles.xml" else source.read(name)
            updated.writestr(name, data)
    appended = load_workbook(appended_path)
    assert appended.active["B3000"].number_format == "0.00"
    original, conditional, extra = appended._differential_styles.styles
    assert original.font.italic and conditional.font.bold
    assert extra.font.underline == "single" and extra.numFmt.formatCode == "0.0000000"
    appended.close()
    streamed = load_workbook(str(target)+".stream.xlsx")
    assert "Discarded" not in streamed.sheetnames
    assert streamed["Labels"]["A1"].value == "Region"
    assert b"4F81BD" in streamed.loaded_theme and b"Cambria" in streamed.loaded_theme
    assert streamed.active.sheet_properties.tabColor.rgb == "FF336699"
    assert streamed.active.auto_filter.ref == "A1:B3001"
    assert streamed.active.protection.sheet and streamed.active.protection.selectLockedCells
    row_break, = streamed.active.row_breaks.brk
    assert (row_break.id, row_break.min, row_break.max, row_break.man) == (10, 0, 1, True)
    rule, = streamed.active.data_validations.dataValidation
    assert (str(rule.sqref), rule.type, rule.operator, rule.formula1) == ("B2", "whole", "greaterThan", "1")
    threshold, = streamed.active.conditional_formatting["B2:B3001"]
    assert threshold.priority == 1 and threshold.formula == ["B2>100"]
    assert threshold.dxfId == 1 and threshold.dxf.font.bold
    count_column = streamed.active.column_dimensions["B"]
    assert count_column.width == 12 and not count_column.hidden
    assert count_column.outlineLevel == 1 and count_column.number_format == "0.00"
    assert streamed.active["B2"].number_format == "0.000"
    assert streamed.active["B3000"].style_id == 1
    assert [cell.value for cell in streamed["Labels"][1]] == ["Region", "Region"]
    assert streamed["Labels"]["A2"].value == "unique"
    assert streamed["Labels"]["A3"].value == "Region"
    assert streamed["Labels"]["B3"].value == 4.5 and streamed["Labels"]["B3"].number_format == "0.00"
    assert streamed.active.sheet_format.outlineLevelCol == 1
    assert streamed.active.sheet_format.defaultRowHeight == 15
    assert streamed.active.sheet_properties.pageSetUpPr.fitToPage
    assert streamed.active.page_setup.orientation == 'landscape'
    assert streamed.active.page_margins.left == 0.9
    assert streamed.active.print_area.endswith('$A$1:$B$3001')
    assert streamed.active.page_setup.fitToWidth == 7
    assert streamed.active.page_setup.fitToHeight == 5
    assert streamed.active.firstHeader.center.text == "Hello Exceljs"
    assert streamed.active.firstFooter.center.text == "Hello World"
    assert streamed.properties.creator == "Reporter"
    assert streamed.properties.lastModifiedBy == "ExcelJS"
    assert streamed.properties.created == streamed.properties.modified == datetime(2024, 3, 21, 1, 2, 3)
    assert streamed.properties.lastPrinted == datetime(2024, 4, 1, 2, 3, 4)
    assert streamed.active["A3"].comment.text == "Row note"
    with ZipFile(str(target) + ".stream.xlsx") as archive:
        drawing = ET.fromstring(archive.read("xl/drawings/vmlDrawing1.vml"))
        assert drawing.findtext(".//{*}Anchor") == "1, 34, 2, 9, 4, 51, 8, 4"
    assert streamed.active["B3000"].value == 3000
    assert streamed.active["B3000"].number_format == "0.00"
    assert streamed.active.max_row == 3001
    assert streamed.active["A3001"].value == "A & 李"
    assert streamed.active["B3001"].value == 3001
    streamed.close()
    simple = load_workbook(str(target)+".inline.xlsx", rich_text=True)
    assert simple.active["A1"].value == "  text Ω "
    assert not simple.active["A1"].font.italic
    assert str(simple.active["B1"].value) == "Bold text"
    assert str(simple.active["B3"].value) == "Edited text"
    assert simple.active["B1"].value[0].font.bold
    assert simple.active["C1"].value == datetime(2024, 6, 1)
    for ref in ['B2', 'B4']:
        assert simple.active[ref].value == 23
        assert simple.active[ref].comment.text == 'Declared'
    assert simple.active["A3"].value == "  text Ω "
    assert simple.active["C3"].value == datetime(2024, 6, 1)
    assert [simple.active[addr].value for addr in ("B5","C5","D5","E5","F5","G5","H5")] == [10,20,"=B5+C5",None,None,40,50]
    simple.close()

print("openpyxl XLSX and Python CSV readback passed")
