#!/bin/sh
# Run from the repository root with optional extra Node binaries.
set -eu
root=$PWD
work=$(mktemp -d)
trap 'rm -rf "$work"' EXIT
npm run build
npm pack --offline --json --ignore-scripts --pack-destination "$work" >"$work/manifest.json"
archive=$(node test/package-contents.mjs "$work/manifest.json")
cp test/types.ts "$work/consumer.mts"
for fixture in test/consumers/*.mts test/consumers/*.cts; do
  sed "s/'exceljs'/'excelts'/g" "$fixture" >"$work/${fixture##*/}"
done
cd "$work"
npm install --ignore-scripts --no-audit --no-fund --offline "./$archive"
# Keep the general consumer check independent of Node declarations. Only
# fixtures importing Node built-ins need the project's pinned @types/node.
mkdir node
mv constructors.mts node/
cp "$root/test/node-events.ts" node/events.mts
"$root/node_modules/.bin/tsc" --strict --target es2022 --module nodenext --noEmit ./*.mts ./*.cts
"$root/node_modules/.bin/tsc" --strict --target es2022 --module nodenext --noEmit \
  --typeRoots "$root/node_modules/@types" --types node ./node/*.mts
cat > smoke.mjs <<'JS'
import { strict as assert } from 'node:assert';
import { createRequire } from 'node:module';
import { mock } from 'node:test';
import { getMaxListeners, setMaxListeners, getEventListeners, once as eventOnce } from 'node:events';
import ExcelTS, { Workbook } from 'excelts';
assert.equal(Workbook, ExcelTS.Workbook);
assert.equal(Workbook, createRequire(import.meta.url)('excelts').Workbook);
assert.equal(new ExcelTS.Anchor().col,0);
assert.equal(new ExcelTS.Anchor({col:1.5,row:2.25}).nativeRowOff,45000);
const book = new Workbook();
assert.equal(book.xlsx.workbook,book);
assert.equal(book.csv.workbook,book);
assert.equal(book.csv.worksheet,null);
const holder = new ExcelTS.ModelContainer();
assert.equal(holder.xlsx.workbook,holder);
const {PassThrough} = await import('node:stream');
const memoryWriter = new ExcelTS.stream.xlsx.WorkbookWriter({useSharedStrings:true});
assert.equal(memoryWriter.zipOptions,undefined);
assert.deepEqual(await memoryWriter.promise,[undefined,undefined]);
const configuredWriter = new ExcelTS.stream.xlsx.WorkbookWriter({zip:{zlib:{level:0}}});
assert.equal(configuredWriter.zipOptions.store,true);
assert.equal(configuredWriter.zipOptions.zlib.level,0);
configuredWriter.addWorksheet('Zip').addRow(['configured']);
await configuredWriter.commit();
const configuredBytes=configuredWriter.stream.read();
assert.equal(configuredBytes[8],0);
assert.match((await new Workbook().xlsx.load(configuredBytes)).model.themes.theme1,/4F81BD/);
const mergedOutput = memoryWriter.addWorksheet('Merged');
mergedOutput.mergeCells('A1:B2');
mergedOutput.getCell('A1').value='I am merged';
mergedOutput.getCell('D1').value=1;
mergedOutput.fillFormula('D2:D4','D1+1',[2,3,4]);
mergedOutput.fillFormula('F2:G3','SUM(𐐀A1,A1𐐀,A1́,éA1,A1)',[1,2,3,4]);
mergedOutput.getRow(2).commit();
assert.equal(mergedOutput.getCell('G3').formula,'SUM(𐐀A1,A1𐐀,A1́,éA1,B2)');
assert.equal(mergedOutput.findRow(2),undefined);
assert.equal(mergedOutput.getCell('D4').formula,'D3+1');
assert.equal(mergedOutput.getCell('D4').result,4);
const mixed=memoryWriter.addWorksheet('Inline',{useSharedStrings:false,tabColor:{theme:4},autoFilter:'A1:B2'});
mixed.addConditionalFormatting({ref:'A1:A2',rules:[{type:'expression',formulae:['TRUE']}]});
assert.equal(mixed.conditionalFormatting[0].rules[0].priority,undefined);
assert.equal(mixed.rId,undefined);
mixed.addRow(['plain']).commit();
assert.equal(mixed.startedData,true);
assert.equal(mixed.hasComments,false);
assert.equal(mixed.committed,false);
mixed.addRow(['shared']);
mixed.getCell('A2').note='Label note';
const registered=memoryWriter.sharedStrings;
const references=memoryWriter.commentRefs;
assert.equal(registered.add('shared'),1);
assert.deepEqual(references,[]);
mixed.useSharedStrings=memoryWriter.useSharedStrings;
assert.equal(mixed.useSharedStrings,true);
const piped = new PassThrough();
const pipedCopy = new Workbook().xlsx.read(piped);
memoryWriter.stream.pipe(piped);
await memoryWriter.commit();
assert.equal((await pipedCopy).getWorksheet().getCell('B2').value,'I am merged');
assert.equal((await pipedCopy).getWorksheet().getCell('D4').formula,'D3+1');
assert.equal((await pipedCopy).getWorksheet().getCell('G3').formula,'SUM(𐐀A1,A1𐐀,A1́,éA1,B2)');
const inlineSheet = (await pipedCopy).getWorksheet('Inline');
assert.equal(registered.count,2);
assert.equal(registered.totalRefs,3);
assert.equal(registered.getString(1),'shared');
assert.deepEqual(references,[{commentName:'comments2',vmlDrawing:'vmlDrawing2'}]);
assert.equal(inlineSheet.getCell('A2').note,'Label note');
assert.equal(mixed.committed,true);
assert.equal(mixed.rId,'rId5');
assert.equal(mixed.conditionalFormatting[0].rules[0].priority,1);
assert.equal(inlineSheet.conditionalFormattings[0].rules[0].priority,1);
assert.equal(inlineSheet.getCell('A1').value,'plain');
assert.equal(inlineSheet.getCell('A2').value,'shared');
assert.equal(inlineSheet.properties.tabColor.theme,4);
assert.equal(inlineSheet.autoFilter,'A1:B2');
const stalled = new PassThrough();
await assert.rejects(book.xlsx.read(stalled, {limits:{timeoutMs:25}}), {code:'LIMIT',limit:'timeoutMs'});
assert.equal(stalled.destroyed,true);
const insertBook=new Workbook();
const insertSheet=insertBook.addWorksheet('Insert','FF003366');
assert.equal(insertSheet.properties.tabColor.argb,'FF003366');
insertSheet.addRow([1,,,4]).font={name:'Heading'};
const insertedBatch=insertSheet.insertRows(2,[[4,5],[6,7]],'i+');
insertedBatch[1].splice(1,1,8,9);
const insertCopy=(await new Workbook().xlsx.load(await insertBook.xlsx.writeBuffer())).getWorksheet();
assert.equal(insertCopy.getCell('C2').font.name,'Heading');
assert.equal(insertCopy.getCell('C2').value,null);
assert.equal(insertCopy.getCell('C3').value,7);
const cellsBook=new Workbook();
const editable=cellsBook.addWorksheet('Cell styles');
editable.mergeCells('A4:B5');
const masterStyle=editable.getCell('A4').style;
const follower=editable.getCell('B5');
follower.value='Hello';
const liveFont={name:'Arial',size:12};
follower.style.font=liveFont;
assert.equal(masterStyle.font,liveFont);
liveFont.size=20;
assert.equal(follower.style,masterStyle);
assert.equal(masterStyle.font.name,'Arial');
editable.unMergeCells('A4');
assert.notEqual(follower.style,masterStyle);
assert.equal(follower.style.font,undefined);
const noted=editable.getCell('B1');
noted.note={texts:[{text:'Check'}]};
noted.note.margins={insetmode:'custom',inset:[0.25,0.25,0.35,0.35]};
noted.note.protection={locked:'False',lockText:'False'};
noted.note.editAs='twoCells';
noted.note.texts=[{text:'Edited',font:{bold:true}}];
editable.getColumn(6).style.numFmt='0.000';
editable.getRow(7).style.font={vertAlign:'superscript'};
editable.getCell('F7').value=2;
editable.getCell('H1').fill={type:'pattern',pattern:'solid',fgColor:{argb:'F08080'}};
editable.getCell('H1').protection={locked:false,hidden:true};
editable.getCell('H1').border={diagonal:{up:true,down:true,style:'thick',color:{argb:'FF0000'}}};
editable.getCell('H2').value={richText:[{text:'This is '},{text:'italic',font:{italic:true}}]};
const linkTip='Name\tPrice\nItem 1';
editable.getCell('J1').value={text:'Report',hyperlink:'https://example.org/report',tooltip:linkTip};
editable.getCell('J2').value={error:'#N/A'};
editable.getCell('J3').value=false;
const grouped=cellsBook.addWorksheet('Groups');
grouped.properties.outlineProperties={summaryRight:false};
grouped.getColumn(3).outlineLevel=1;
grouped.properties.outlineLevelCol=2;
grouped.getRow(3).outlineLevel=1;
grouped.properties.outlineLevelRow=1;
grouped.addConditionalFormatting({ref:'A1:E7',rules:[
  {type:'expression',formulae:['TRUE'],priority:2147483647},
  {type:'expression',formulae:['MOD(ROW()+COLUMN(),2)=0']}
]});
const cellsCopy=await new Workbook().xlsx.load(await cellsBook.xlsx.writeBuffer());
assert.equal(cellsCopy.getWorksheet().getCell('A4').font.size,20);
assert.deepEqual(cellsCopy.getWorksheet().getCell('B1').note,noted.note);
assert.deepEqual(cellsCopy.getWorksheet().getCell('F7').font,{vertAlign:'superscript'});
assert.equal(cellsCopy.getWorksheet().getCell('F7').numFmt,'0.000');
const coral=cellsCopy.getWorksheet().getCell('H1');
assert.equal(coral.fill.fgColor.argb,'FFF08080');
assert.equal(coral.border.diagonal.color.argb,'FFFF0000');
assert.deepEqual(coral.protection,{locked:false,hidden:true});
assert.equal(cellsCopy.getWorksheet().getCell('H2').text,'This is italic');
assert.equal(cellsCopy.getWorksheet().getCell('J1').value.tooltip,linkTip);
assert.equal(cellsCopy.getWorksheet().getCell('J2').text,'#N/A');
assert.equal(cellsCopy.getWorksheet().getCell('J3').value,false);
const groupCopy=cellsCopy.getWorksheet('Groups');
assert.deepEqual(groupCopy.properties.outlineProperties,{summaryBelow:true,summaryRight:false});
assert.equal(groupCopy.getColumn(3).collapsed,false);
assert.equal(groupCopy.getRow(3).collapsed,true);
assert.deepEqual(groupCopy.conditionalFormattings[0].rules.map(rule=>rule.priority),[2147483647,1]);
const rowsBook=new Workbook();
const inheritedSheet=rowsBook.addWorksheet('Batch');
inheritedSheet.addRow([1,,,4]).font={bold:true};
const inheritedRows=inheritedSheet.addRows([,[2,3],,[3,4]],'i+');
assert.deepEqual(inheritedRows.map(row=>row.number),[2,3]);
assert.equal(inheritedRows[0].findCell(2).font.bold,true);
const inheritedCopy=await new Workbook().xlsx.load(await rowsBook.xlsx.writeBuffer());
assert.equal(inheritedCopy.getWorksheet().getCell('B3').font.bold,true);
const colsBook=new Workbook();
const columns=colsBook.addWorksheet('Columns');
columns.getColumn(5).outlineLevel=1;
columns.getColumn(7).values=[,,2,3,,5,,7,,,,11];
columns.spliceColumns(3,2);
assert.equal(columns.columnCount,7);
assert.equal(columns.findCell('G11').value,null);
const cut=(await new Workbook().xlsx.load(await colsBook.xlsx.writeBuffer())).getWorksheet();
assert.equal(cut.columnCount,5);
assert.equal(cut.getColumn(3).width,9);
assert.equal(cut.getCell('E11').value,11);
const ioBook=new Workbook();
ioBook.views=[{activeTab:0}];
const ioSheet=ioBook.addWorksheet('Example');
ioBook.addWorksheet('Cover').orderNo=0;
assert.equal(ioBook.worksheets[0].name,'Cover');
assert.equal(ioBook.getWorksheet(),ioSheet);
assert.equal(ioSheet.headerFooter.firstHeader,null);
assert.equal(ioSheet.headerFooter.differentFirst,false);
ioSheet.headerFooter.oddFooter='&Lexceljs&C&F&RPage &P';
ioSheet.pageSetup.printArea='A1:G10&&A11:G20';
ioSheet.views=[{state:'split',xSplit:2000,ySplit:3000,topLeftCell:'G10',activeCell:'A1'}];
ioSheet.autoFilter={from:'D3',to:{row:7,column:5}};
ioSheet.autoFilter.to.column=8;
ioSheet.getCell('A1').value='A';
ioSheet.getCell('A1').sheetName='Temporary';
assert.equal(ioSheet.getCell('A1').fullAddress.sheetName,'Example');
ioSheet.getRow(1).outlineLevel=2;
ioSheet.getRow(1).outlineLevel=undefined;
assert.equal(ioSheet.getRow(1).outlineLevel,0);
ioSheet.getCell('A1').dataValidation={type:'list',formulae:['"A,B"']};
ioSheet.getCell('A1').name='PI';
ioSheet.getCell('A1').names=['thing1','thing2'];
ioSheet.getCell('A1').removeName('thing1');
ioSheet.getCell('A2').dataValidation={type:'whole',operator:'notEqual',formulae:[5],showErrorMessage:true,errorStyle:'error'};
const transfer=new PassThrough();
const ioReader=new Workbook();
const pendingRead=ioReader.xlsx.read(transfer);
await ioBook.xlsx.write(transfer);
assert.equal(await pendingRead,ioReader);
assert.deepEqual(ioReader.worksheets.map(s=>[s.name,s.id,s.orderNo]),[['Cover',2,0],['Example',1,1]]);
const reordered=new Workbook();
const snapshot=ioReader.model;
snapshot.sheets.reverse();
reordered.model=snapshot;
assert.deepEqual(reordered.worksheets.map(s=>s.name),['Example','Cover']);
assert.equal(ioBook.creator,undefined);
assert.equal(ioBook.title,'');
assert.equal(ioBook.model.creator,'Unknown');
assert.deepEqual(ioReader.views,[{x:0,y:0,width:12000,height:24000,visibility:'visible',activeTab:0}]);
assert.deepEqual(ioReader.getWorksheet().headerFooter,{oddFooter:'&Lexceljs&C&F&RPage &P'});
assert.equal(ioReader.getWorksheet().pageSetup.printArea,'A1:G10&&A11:G20');
assert.equal(ioReader.getWorksheet().autoFilter,'D3:H7');
const splitView=ioReader.getWorksheet().views[0];
assert.deepEqual([splitView.activePane,splitView.activeCell,splitView.topLeftCell,splitView.zoomScale],['topLeft','A1','G10',100]);
assert.equal(ioReader.lastModifiedBy,'Unknown');
assert.equal(ioReader.getWorksheet().getCell('A1').sheetName,undefined);
assert.equal(transfer.writableFinished,true);
assert.equal(ioReader.getWorksheet().getCell('A1').dataValidation.type,'list');
assert.deepEqual(ioReader.getWorksheet().getCell('A1').names,['thing2']);
assert.equal(ioReader.getWorksheet().getCell('A2').dataValidation.errorStyle,'stop');
assert.equal(ioSheet.getCell('A2').dataValidation.errorStyle,'error');
const ioFile='io-'+process.version+'.xlsx';
await ioBook.xlsx.writeFile(ioFile);
const fromFile=await new Workbook().xlsx.readFile(ioFile);
assert.equal(fromFile.getWorksheet().getCell('A1').value,'A');
const omitted=await new Workbook().xlsx.load(await fromFile.xlsx.writeBuffer(),{ignoreNodes:['dataValidations']});
assert.equal(omitted.getWorksheet().getCell('A1').dataValidation,undefined);
assert.equal(omitted.getWorksheet().getCell('A1').value,'A');
const pendingCsv=new PassThrough();
const stopCsv=new AbortController();
const importing=book.csv.read(pendingCsv,{signal:stopCsv.signal});
setImmediate(()=>stopCsv.abort());
await assert.rejects(importing,{name:'AbortError'});
assert.equal(pendingCsv.destroyed,true);
assert.equal(book.worksheets.length,0);
const xmlPart = async function* () {
  yield Buffer.from('<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><workbookPr date1904="1"/></workbook>');
};
assert.equal((await book.xlsx.parseWorkbook(xmlPart())).properties.date1904, true);
book.language='th-TH';
book.revision=42;
book.contentStatus='Reviewed';
const sheet = book.addWorksheet();
sheet.getColumn('B').width = 14;
sheet.getRow(1).values = [0, false, 'data', new Date('2026-01-01T00:00:00Z')];
sheet.getCell('E1').value = {formula:'SUM(A1)',result:0};
sheet.getCell('D1').numFmt='yyyy-mm-dd';
assert.equal(sheet.getCell('E1').toCsvString(),'0');
const cleared=sheet.getCell('F1');
cleared.value='old';
cleared.value=undefined;
assert.equal(cleared.value,null);
assert.equal(cleared.text,'');
const pathFill={type:'gradient',gradient:'path',center:{left:0.2,top:0.3,right:0,bottom:0.55},stops:[{position:0,color:{argb:'FF112233'}},{position:1,color:{argb:'FF99CCFF'}}]};
sheet.getCell('C1').fill=pathFill;
sheet.getCell('A1').border={bottom:{style:'thin',color:{theme:1}}};
sheet.mergeCells('A2:C2');
sheet.fillFormula('F2:G3','A1*2',[0,2,4,6]);
sheet.fillFormula('K4:L5','SUM($A:B,$1:2)',[1,2,3,4]);
sheet.fillFormula('K7:L8',"SUM(Costs[Cost '] Q1],C1)",[1,2,3,4]);
sheet.views = [{state:'frozen',ySplit:1}];
sheet.addConditionalFormatting({ref:'A1:A3',rules:[{type:'iconSet',iconSet:'3Stars',custom:true,icons:[{iconSet:'NoIcons'},{iconSet:'3Flags'},{iconSet:'5Boxes',iconId:4}]},{type:'dataBar',gradient:false,negativeBarColorSameAsPositive:false,negativeFillColor:{argb:'FFFF0000'}}]});
sheet.addTable({name:'Sales',ref:'H1',totalsRow:true,style:{theme:'TableStyleMedium28'},columns:[{name:'Item',totalsRowFunction:'none'},{name:'Units',totalsRowFunction:'sum'}],rows:[['Pen',5]]});
sheet.getCell('I2').numFmt='0.00';
const salesTable=sheet.getTable('Sales');
assert.equal(sheet.tables.Sales,salesTable);
const salesUnits=salesTable.getColumn(1);
assert.equal(salesUnits.table,salesTable);
assert.equal(salesUnits.column,salesTable.table.columns[1]);
assert.equal(salesUnits.index,1);
salesUnits.style={font:{bold:true,name:'Comic Sans MS'}};
salesTable.commit();
sheet.getCell('I2').value=42;
sheet.getCell('I3').value={formula:'I2*2',result:84};
salesTable.commit();
const protecting=sheet.protect('Synthetic',{spinCount:5,sort:true});
await assert.rejects(sheet.protect('Invalid',{sort:1}),TypeError);
await protecting;
const parsed={
  sheets:[{id:1,name:'Items',rId:'rId1'}],
  workbookRels:[{Id:'rId1',Type:'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet',Target:'worksheets/sheet1.xml'}],
  worksheetHash:{'xl/worksheets/sheet1.xml':{sheetNo:1,rows:[]}}
};
book.xlsx.reconcile(parsed);
assert.equal(parsed.worksheets[0].name,'Items');
const exportModel=book.model;
book.xlsx.prepareModel(exportModel,{});
const parts=new Map();
const destination={append(content,{name}){parts.set(name,content);}};
await book.xlsx.addOfficeRels(destination);
await book.xlsx.addWorksheets(destination,exportModel);
book.xlsx.addTables(destination,exportModel);
assert.match(parts.get('_rels/.rels'), /xl\/workbook.xml/);
assert.match(parts.get('xl/worksheets/sheet1.xml'), /tableParts/);
assert.match(parts.get('xl/tables/table1.xml'), /Sales/);
const modeled=new Workbook();
modeled.model=book.model;
assert.equal(modeled.getWorksheet().getCell('C2').master.address,'A2');
assert.equal(modeled.getWorksheet().getTable('Sales').name,'Sales');
modeled.model={...modeled.model,themes:{theme1:'<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:clrScheme/><a:fontScheme/><a:fmtScheme/></a:themeElements></a:theme>'}};
const themed=await new Workbook().xlsx.load(await modeled.xlsx.writeBuffer());
assert.ok(themed.model.themes.theme1);
themed.clearThemes();
assert.equal(themed.model.themes,undefined);
const rowState=sheet.getRow(1).model;
assert.equal(rowState.cells.find(item=>item.address==='E1').result,0);
const temporary=modeled.getWorksheet().getCell('N1');
temporary.merge(modeled.getWorksheet().getCell('C1'));
assert.equal(temporary.value,'data');
temporary.unmerge();
temporary.destroy();
modeled.getWorksheet().getRow(1).commit();
modeled.getWorksheet().commit();
const area = book.definedNames.getMatrix('Report');
const namedPoint={sheetName:sheet.name,row:1,col:3};
const namedSheet=area.findSheet(namedPoint,true);
assert.equal(book.definedNames.matrixMap.Report,area);
assert.equal(area.sheets[sheet.name],namedSheet);
const namedRow=area.findSheetRow(namedSheet,namedPoint,true);
assert.equal(area.findSheet(namedPoint,false),namedSheet);
area.getCellAt(sheet.name,1,3);
assert.equal(namedRow[3].address,'C1');
area.removeCellEx(namedPoint);
assert.equal(3 in namedRow,false);
area.template={report:{status:'pending'}};
const restoredPoint=area.findRowCell(namedRow,namedPoint,true);
assert.equal(restoredPoint.report.status,'pending');
assert.notEqual(restoredPoint.report,area.template.report);
assert.equal(namedRow[3],restoredPoint);
delete namedRow[3];
assert.equal(area.findCellAt(sheet.name,1,3),undefined);
namedRow[3]=restoredPoint;
area.addCellEx({...namedPoint,col:8});
namedRow.length=4;
assert.deepEqual(Object.keys(namedRow),['3']);
area.addCellEx({...namedPoint,row:5});
area.addCellEx({...namedPoint,row:8});
delete namedSheet[5];
namedSheet.length=6;
namedSheet[1]=[,,,restoredPoint];
assert.deepEqual(Object.keys(namedSheet),['1']);
assert.equal(area.findCellAt(sheet.name,1,3).address,'C1');
const extent=sheet.dimensions;
extent.decode([2,2,4,4,'Items']);
extent.expandToAddress('F8');
assert.equal(extent.range,'Items!B2:F8');
const liveExtent=extent.model;
liveExtent.top=1;
extent.right=8;
assert.equal(liveExtent.right,8);
assert.equal(extent.range,'Items!B1:H8');
const bytes = await book.xlsx.writeBuffer();
assert.deepEqual([...bytes.slice(0,4)], [80,75,3,4]);
const simple = await book.xlsx.writeBuffer({useSharedStrings:false,useStyles:false,zip:{compression:'STORE'}});
assert.equal(simple[8],0);
assert.equal((await new Workbook().xlsx.load(simple)).getWorksheet().getCell('C1').value,'data');
const selected = (await new Workbook().xlsx.load(bytes,{ignoreNodes:['tableParts','mergeCells','sheetProtection']})).getWorksheet();
assert.equal(selected.getTables().length,0);
assert.equal(selected.getCell('C2').isMerged,false);
assert.ok(!selected.sheetProtection);
const reloaded = await new Workbook().xlsx.load(bytes);
assert.deepEqual(reloaded.getWorksheet().getCell('C1').fill,pathFill);
assert.equal(reloaded.language,'th-TH');
assert.equal(reloaded.revision,42);
assert.equal(reloaded.contentStatus,'Reviewed');
assert.equal(reloaded.definedNames.matrixMap.Report.sheets[sheet.name][1][3].address,'C1');
assert.equal(reloaded.definedNames.matrixMap.Report.sheets[sheet.name][1][3].report,undefined);
assert.equal(reloaded.definedNames.getMatrix('Report').map(x=>x.address).join(','),'C1');
assert.equal(reloaded.getWorksheet().conditionalFormattings[0].rules[0].iconSet,'3Stars');
assert.deepEqual(reloaded.getWorksheet().conditionalFormattings[0].rules[0].icons[2],{iconSet:'5Boxes',iconId:4});
assert.equal(reloaded.getWorksheet().conditionalFormattings[0].rules[1].gradient,false);
assert.equal(reloaded.getWorksheet().conditionalFormattings[0].rules[1].negativeFillColor.argb,'FFFF0000');
assert.equal(reloaded.getWorksheet().getTable('Sales').getColumn(1).name,'Units');
assert.equal(reloaded.getWorksheet().getCell('I2').numFmt,'0.00');
assert.equal(reloaded.getWorksheet().getCell('H3').value,'Total');
assert.equal(reloaded.getWorksheet().getCell('I2').value,42);
assert.deepEqual(reloaded.getWorksheet().getCell('I3').value,{formula:'I2*2',result:84});
assert.equal(reloaded.getWorksheet().getCell('I2').font.bold,true);
assert.equal(reloaded.getWorksheet().getTable('Sales').theme,'TableStyleMedium28');
assert.equal(reloaded.getWorksheet().sheetProtection.sort,true);
assert.equal(reloaded.getWorksheet().getCell('E1').result,0);
assert.equal(reloaded.getWorksheet().getCell('A1').border.bottom.color.theme,1);
assert.equal(reloaded.getWorksheet().getCell('G3').formula,'B2*2');
assert.equal(reloaded.getWorksheet().getCell('3','7'),reloaded.getWorksheet().findCell(3,'7'));
assert.equal(reloaded.getWorksheet().getCell('L5').formula,'SUM($A:C,$1:3)');
assert.equal(reloaded.getWorksheet().getCell('L8').formula,"SUM(Costs[Cost '] Q1],D2)");
assert.equal(reloaded.getWorksheet().getCell('G3').result,6);
assert.equal(reloaded.getWorksheet().getCell('D1').value.toISOString(),'2026-01-01T00:00:00.000Z');
const dates=new Workbook();
const parsedDates=await dates.csv.read((async function*(){yield '29 Feb 2024 12:03 PM';})(),{dateFormats:['DD MMM YYYY h:mm A']});
assert.equal(parsedDates.getCell('A1').value.getHours(),12);
assert.equal(String(await dates.csv.writeBuffer({dateFormat:'ddd D MMMM YY h:mm a'})), 'Thu 29 February 24 12:03 pm');
const today=new Date().toDateString();
const partialDates=await dates.csv.read((async function*(){ yield '13:14,09'; })(),{dateFormats:['HH:mm','DD']});
const clock=partialDates.getCell('A1').value;
assert.ok([today,new Date().toDateString()].includes(clock.toDateString()));
assert.equal(clock.getHours(),13);
assert.equal(clock.getMinutes(),14);
assert.equal(partialDates.getCell('B1').value,9);
dates.definedNames.add('sheet1!A1');
assert.deepEqual(parsedDates.getCell('A1').names,['undefined']);
const spaced=await new Workbook().csv.read((async function*(){yield ' "skip\nline",header\n1,  '; yield '"a,b"';})(),{parserOptions:{skipLines:1}});
assert.deepEqual(spaced.getRow(1).values,[,1,'a,b']);
const mergeBook=new Workbook();
const mergeSheet=mergeBook.addWorksheet();
mergeSheet.mergeCells('C2:D2');
assert.equal(mergeSheet.dimensions.range,'D2:D2');
assert.equal(mergeSheet.columnCount,4);
assert.equal(mergeSheet.actualColumnCount,1);
assert.equal(mergeSheet.actualRowCount,1);
assert.equal(mergeSheet.getRow(2).actualCellCount,1);
assert.equal(mergeSheet.findCell('D2'),undefined);
mergeSheet.unMergeCells('C2');
mergeSheet.getCell('A1').value='x';
mergeSheet.mergeCells('A1:B2');
assert.equal(mergeSheet.getSheetValues()[2][2],'x');
assert.equal(mergeSheet.getColumn(2).values[2],'x');
assert.equal(mergeSheet.getRow(1).values[2],'x');
assert.equal(mergeSheet.findCell('B2'),undefined);
assert.equal(mergeSheet.findCell('B1'),undefined);
assert.equal(new TextDecoder().decode(await mergeBook.csv.writeBuffer()),'x,x\nx,x');
const hiddenHeaders={headers:['id'],writeHeaders:false,quoteColumns:{id:true}};
assert.equal(new TextDecoder().decode(await mergeBook.csv.writeBuffer({formatterOptions:hiddenHeaders})),'"x",x\n"x",x');
mergeSheet.getCell('A1').font={bold:true};
mergeSheet.duplicateRow(2,1,true);
assert.equal(mergeSheet.getCell('B3').value,'x');
assert.equal(mergeSheet.getCell('B3').isMerged,false);
assert.equal(mergeSheet.getCell('B3').font.bold,true);
assert.equal(mergeSheet.findCell('B2'),undefined);
const visited=[];
assert.throws(()=>mergeSheet.eachRow({maxMergedCells:2},()=>{}),/merged cell limit/i);
mergeSheet.eachRow({maxMergedCells:3},r=>r.eachCell(c=>visited.push(c.address)));
assert.equal(visited.join(','),'A1,B1,A2,B2,A3,B3');
const seenColumn=[];
mergeSheet.getColumn(4).eachCell(c=>seenColumn.push(c.address));
assert.equal(seenColumn.join(','),'D1,D2,D3');
const live=mergeBook.addWorksheet('Live');
live.getCell('A1').value=1;
live.getCell('C1').value=3;
live.getCell('A4').value=4;
const walk=[];
live.eachRow(r=>r.eachCell(c=>{
  walk.push(c.address);
  if(c.address==='A1'){
    live.getCell('B1').value=2;
    live.getCell('B2').value=3;
    live.getCell('A5').value=5;
  }
}));
assert.equal(walk.join(','),'A1,B1,C1,B2,A4');
const literalTsv=await new Workbook().csv.read((async function*(){yield '"李"\t{"formula":'; yield '"6*7","result":42}';})(),{parserOptions:{delimiter:'\t',quote:false},map:(v,i)=>i===1?JSON.parse(v):v});
assert.equal(literalTsv.getCell('A1').value,'"李"');
assert.equal(literalTsv.getCell('B1').result,42);
const csvBook=new Workbook();
await csvBook.csv.read((async function*(){yield 'id,name\n1,"李, Ada"';})());
const mapped = await csvBook.csv.writeBuffer({formatterOptions:{headers:true,transform:([id,name])=>({key:id,value:name})}});
assert.equal(new TextDecoder().decode(mapped),'key,value\nid,name\n1,"李, Ada"');
assert.equal(new TextDecoder().decode(await csvBook.csv.writeBuffer()), 'id,name\n1,"李, Ada"');
assert.deepEqual(await csvBook.csv.writeBuffer({encoding:'latin1'}),await csvBook.csv.writeBuffer());
assert.throws(()=>csvBook.csv.writeFile('unused.csv',{encoding:'bogus'}),{code:'ERR_INVALID_ARG_VALUE'});
mock.timers.enable({apis:['Date'],now:new Date(2024,6,13,12,34,57)});
const writer=new ExcelTS.stream.xlsx.WorkbookWriter({zip:{forceZip64:true,forceLocalTime:true,zlib:{chunkSize:2048,windowBits:13,memLevel:5,strategy:1,level:3}},useStyles:true,creator:'Reporter',created:new Date('2024-01-01T00:00:00Z')});
const mediaId=writer.addImage({extension:'png',base64:'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII='});
const finalId=writer.addImage({extension:'gif',base64:'R0lGODlhAQABAIAAAAAAAP///ywAAAAAAQABAAACAUwAOw=='});
const archives=await writer.addMedia();
assert.equal(archives.length,2);
assert.ok(archives.every(handle=>handle===writer.zip));
const archiveEvents=[];
let archiveBytes=0;
writer.zip.on('data',chunk=>{archiveBytes+=chunk.length;});
writer.zip.on('entry',entry=>archiveEvents.push(entry.name));
const log=writer.addWorksheet('Records');
const logStyleId=writer.styles.addStyleModel({fill:pathFill});
assert.equal(logStyleId,1);
assert.equal(writer.styles.addDxfStyle({font:{bold:true}}),0);
class PictureLink {
  get hyperlink(){return 'https://example.org/report'}
  get tooltip(){return 'Report'}
}
log.addImage(mediaId,{tl:{col:1.5,row:1.5},ext:{width:500,height:200},hyperlinks:new PictureLink()});
log.addBackgroundImage(mediaId);
log.addBackgroundImage(finalId);
assert.equal(log.getBackgroundImageId(),finalId);
const sheetEvents=[];
log.stream.once('finish',()=>sheetEvents.push('finish'));
log.stream.once('zipped',()=>sheetEvents.push('zipped'));
for (let n=1;n<900;n++){
  const row=log.addRow(['User '+n,n]);
  if(n===1) row.getCell(1).fill=pathFill;
  row.commit();
}
assert.equal(await log.stream.write('<row r="900"><c r="B900"><v>900</v></c></row>'),true);
assert.equal(log.findRow(1),undefined);
await writer.commit();
mock.timers.reset();
assert.deepEqual(sheetEvents,['zipped','finish']);
const streamed=writer.stream.read();
assert.equal(writer.zip.pointer(),streamed.length);
assert.equal(archiveBytes,streamed.length);
assert.ok(archiveEvents.includes('xl/worksheets/sheet1.xml'));
assert.equal(archiveEvents.filter(name=>name.startsWith('xl/media/')).length,2);
assert.equal(streamed.readUInt16LE(10),(12<<11)|(34<<5)|28);
assert.equal(streamed.readUInt16LE(12),((2024-1980)<<9)|(7<<5)|13);
assert.equal(streamed.readUInt32LE(streamed.length-98),0x06064b50);
assert.equal(streamed.readUInt32LE(streamed.length-42),0x07064b50);
const written=await new Workbook().xlsx.load(streamed);
assert.equal(written.creator,'Reporter');
assert.equal(written.lastModifiedBy,'ExcelJS');
assert.equal(written.modified.toISOString(),'2024-01-01T00:00:00.000Z');
assert.deepEqual(written.getWorksheet().getCell('A1').fill,pathFill);
assert.equal(written.getImage(written.getWorksheet().getBackgroundImageId()).extension,'gif');
assert.equal(written.getImage(0).buffer.length,68);
assert.equal(written.media[0].name,'image0');
assert.equal(written.model.media[0].index,0);
const picture=written.getWorksheet().getImages()[0].range;
assert.deepEqual(picture.hyperlinks,{hyperlink:'https://example.org/report',tooltip:'Report'});
assert.deepEqual(picture.ext,{width:500,height:200});
assert.equal(picture.tl.nativeColOff,320000);
written.getWorksheet().getCell('C1').value={text:'Jump',hyperlink:"#'Records'!B900"};
written.getWorksheet().getCell('D1').value={text:'Price',hyperlink:"#'Records'!Item.Price"};
const jump=await new Workbook().xlsx.load(await written.xlsx.writeBuffer());
assert.equal(jump.getWorksheet().getCell('D1').hyperlink,"#'Records'!Item.Price");
assert.equal(jump.getWorksheet().getCell('C1').hyperlink,"#'Records'!B900");
const reader=new ExcelTS.stream.xlsx.WorkbookReader((async function*(){yield streamed;})(),{styles:'cache'});
let rows=0;
assert.equal(reader.stream,undefined);
assert.equal(reader.workbookRels,undefined);
for await(const sheet of reader){
  assert.equal(reader.stream,reader.input);
  assert.equal(typeof sheet.iterator[Symbol.asyncIterator],'function');
  for await(const row of sheet)assert.equal(row.number,++rows);
}
assert.equal(reader.workbookRels.find(rel=>rel.Type.endsWith('/worksheet')).Target,'worksheets/sheet1.xml');
assert.equal(rows,900);
assert.deepEqual(reader.styles.getStyleModel(logStyleId).fill,pathFill);
assert.equal(reader.styles.getDxfStyle(0).font.bold,true);
const sharedBook=new Workbook();
sharedBook.addWorksheet().addRow(['Name','Name','李']);
const sharedInput=await sharedBook.xlsx.writeBuffer();
const emitted=new ExcelTS.stream.xlsx.WorkbookReader((async function*(){yield sharedInput;})(),{sharedStrings:'emit'});
const emittedNames=[];
const readingNames=emitted.read();
emitted.on('shared-strings',entry=>emittedNames.push(entry));
await readingNames;
assert.deepEqual(emittedNames,[{index:0,text:'Name'},{index:1,text:'李'}]);
const parsedNames=[];
const entries=new ExcelTS.stream.xlsx.WorkbookReader((async function*(){yield sharedInput;})(),{sharedStrings:'emit',worksheets:'ignore'});
for await(const item of entries.parse()){
  assert.equal(item.eventType,'shared-strings');
  assert.deepEqual({...item},item.value);
  parsedNames.push(item.value);
}
assert.deepEqual(parsedNames,emittedNames);
const callbacks=new ExcelTS.stream.xlsx.WorkbookReader((async function*(){yield streamed;})());
setMaxListeners(15,callbacks);
assert.equal(getMaxListeners(callbacks),15);
const finishedEvents=eventOnce(callbacks,'finished');
let firstRow;
function first(row){assert.equal(this.name,'Records');firstRow=row.number;}
callbacks.prependOnceListener('worksheet',function(tab){
  assert.equal(this,callbacks);
  tab.setMaxListeners(0);
  assert.equal(getMaxListeners(tab),0);
  tab.once('row',first);
  assert.equal(getEventListeners(tab,'row')[0],first);
  assert.equal(tab.rawListeners('row')[0].listener,first);
});
await callbacks.read();
assert.deepEqual(await finishedEvents,[]);
assert.equal(firstRow,1);
assert.equal(callbacks.listenerCount('worksheet'),0);
assert.equal(written.getWorksheet().getCell('B900').value,900);
assert.ok(Buffer.isBuffer(await written.xlsx.writeBuffer()));
assert.ok(Buffer.isBuffer(await written.csv.writeBuffer()));
class Alternative extends Promise {}
ExcelTS.config.setValue('promise',Alternative);
const boxed=new ExcelTS.ModelContainer(written.model);
const alternate=boxed.xlsx.writeBuffer();
assert.ok(alternate instanceof Alternative);
await alternate;
ExcelTS.config.setValue('promise',Promise);
console.log('Packed consumer passed on', process.version);
JS
for runtime in node "$@"; do
  "$runtime" smoke.mjs
done

# Exercise both the consumer's own build and the shipped classic scripts.
"$root/node_modules/.bin/esbuild" excelts --bundle --platform=browser --format=iife --global-name=ExcelTS --outfile=browser.js
cp "$root/test/browser-vm.mjs" .
cat > smoke-browser.mjs <<'JS'
import assert from 'node:assert/strict';
import { browserScript } from './browser-vm.mjs';
const {api: ExcelTS} = browserScript(process.argv[2]);
const browser = {ExcelTS};
assert.throws(()=>new browser.ExcelTS.stream.xlsx.WorkbookWriter(), /require Node/);
assert.throws(()=>new browser.ExcelTS.stream.xlsx.WorkbookReader('input.xlsx'), /require Node/);
const book = new browser.ExcelTS.Workbook();
book.views=[{activeTab:0}];
assert.equal(typeof browser.ExcelTS.config.setValue,'function');
assert.equal(typeof browser.ExcelTS.ModelContainer,'function');
book.addWorksheet().addRow(['browser',{text:'web',hyperlink:'https://example.org'}]);
assert.equal(book.getWorksheet().headerFooter.oddHeader,null);
book.getWorksheet().headerFooter.oddHeader='&C&A';
book.getWorksheet().views=[{state:'frozen',xSplit:2,ySplit:3,topLeftCell:'G10',activeCell:'A1'}];
book.getWorksheet().autoFilter={from:'A1',to:'C1'};
book.getWorksheet().getCell('A1').dataValidation={type:'whole',operator:'notEqual',formulae:[5],errorStyle:'error'};
book.getWorksheet().getCell('A1').note={texts:[{text:'Amount'}]};
book.getWorksheet().getCell('A1').note.editAs='oneCells';
book.getWorksheet().getCell('A1').alignment={textRotation:-45};
book.getWorksheet().addConditionalFormatting({ref:'A1:B2',rules:[{type:'expression',formulae:['A1>0'],style:{font:{bold:true}}}]});
assert.deepEqual([...(await book.xlsx.writeBuffer()).slice(0,4)], [80,75,3,4]);
const gif=book.addImage({extension:'gif',base64:'R0lGODlhAQABAIAAAAAAAP///ywAAAAAAQABAAACAUwAOw=='});
book.getWorksheet().addImage(gif,{tl:{col:1.5,row:1.5},br:{col:3.5,row:5.5},hyperlinks:{get hyperlink(){return 'https://example.org/report'}}});
const protecting=book.getWorksheet().protect('Synthetic',{spinCount:5});
await assert.rejects(book.getWorksheet().protect('Invalid',{formatRows:1}),{name:'TypeError'});
await protecting;
await book.xlsx.load(await book.xlsx.writeBuffer());
assert.deepEqual({...book.views[0]},{x:0,y:0,width:12000,height:24000,visibility:'visible',activeTab:0});
assert.equal(book.getWorksheet().headerFooter.oddHeader,'&C&A');
assert.equal(book.getWorksheet().views[0].zoomScaleNormal,100);
assert.equal(book.getWorksheet().views[0].activeCell,'A1');
assert.equal(book.getWorksheet().autoFilter,'A1:C1');
assert.equal(book.getWorksheet().sheetProtection.spinCount,5);
book.getWorksheet().unprotect();
assert.equal(book.getWorksheet().sheetProtection,null);
assert.equal(book.getWorksheet().getImages()[0].range.hyperlinks.hyperlink,'https://example.org/report');
assert.equal(book.getWorksheet().getImages()[0].range.br.row,5.5);
assert.equal(book.creator,'Unknown');
assert.equal(book.getWorksheet().getCell('A1').value, 'browser');
assert.equal(book.getWorksheet().conditionalFormattings[0].rules[0].style.font.bold,true);
assert.equal(book.getWorksheet().getCell('A1').dataValidation.errorStyle,'stop');
assert.equal(book.getWorksheet().getCell('A1').note.editAs,'oneCells');
assert.equal(book.getWorksheet().getCell('A1').alignment.textRotation,-45);
await assert.rejects(book.xlsx.readFile('unused.xlsx'), /requires Node/);
await assert.rejects(book.xlsx.writeFile('unused.xlsx'), /requires Node/);
assert.equal(new TextDecoder().decode(await book.csv.writeBuffer()),'browser,https://example.org');
const tableSheet=new browser.ExcelTS.Workbook().addWorksheet();
tableSheet.getCell('D5').alignment={horizontal:'right'};
const movedTable=tableSheet.addTable({name:'Items',ref:'A1',columns:[{name:'Name'}],rows:[['Pen']]});
movedTable.ref='D4';
movedTable.getColumn(0).style={font:{bold:true}};
movedTable.commit();
assert.equal(tableSheet.getCell('D5').alignment.horizontal,'right');
assert.equal(tableSheet.getCell('D5').font.bold,true);
tableSheet.getColumn('F').style.numFmt='0.00%';
tableSheet.getRow(7).style.font={name:'Heading'};
assert.equal(tableSheet.getCell('F7').numFmt,'0.00%');
assert.equal(tableSheet.getCell('F7').font.name,'Heading');
tableSheet.getCell('H1').fill={type:'pattern',pattern:'solid',fgColor:{argb:'F08080'}};
assert.equal(tableSheet.getCell('H1').fill.fgColor.argb,'FFF08080');
tableSheet.getColumn(3).outlineLevel=1;
tableSheet.properties.outlineLevelCol=1;
assert.equal(tableSheet.getColumn(3).collapsed,true);
tableSheet.properties.outlineLevelCol=2;
assert.equal(tableSheet.getColumn(3).collapsed,false);
const mergedSource=new browser.ExcelTS.Workbook().addWorksheet();
mergedSource.mergeCells('B1:D2');
mergedSource.getCell('D2').style.font={italic:true};
assert.equal(mergedSource.getCell('D2').style,mergedSource.getCell('B1').style);
assert.equal(mergedSource.addRow([1,2,3,4],'i').getCell(3).font.italic,true);
assert.equal(mergedSource.insertRow(3,[1,2,3,4],'i').getCell(3).font.italic,true);
const sparse=new browser.ExcelTS.Workbook().addWorksheet().getRow(1);
sparse.getCell(7).value=11;
sparse.splice(3,2);
assert.equal(sparse.cellCount,7);
assert.equal(sparse.getCell(5).value,11);
assert.equal(sparse.findCell(7).value,null);
const mergeBook=new browser.ExcelTS.Workbook();
const mergeSheet=mergeBook.addWorksheet();
mergeSheet.mergeCells('C2:D2');
assert.equal(mergeSheet.dimensions.range,'D2:D2');
assert.equal(mergeSheet.columnCount,4);
assert.equal(mergeSheet.actualColumnCount,1);
assert.equal(mergeSheet.actualRowCount,1);
assert.equal(mergeSheet.getRow(2).actualCellCount,1);
assert.equal(mergeSheet.findCell('D2'),undefined);
mergeSheet.unMergeCells('C2');
mergeSheet.getCell('A1').value='x';
mergeSheet.mergeCells('A1:B2');
assert.equal(mergeSheet.getSheetValues()[2][2],'x');
assert.equal(mergeSheet.getColumn(2).values[2],'x');
assert.equal(mergeSheet.getRow(1).values[2],'x');
assert.equal(mergeSheet.findCell('B2'),undefined);
assert.equal(mergeSheet.findCell('B1'),undefined);
assert.equal(new TextDecoder().decode(await mergeBook.csv.writeBuffer()),'x,x\nx,x');
const hiddenHeaders={headers:['id'],writeHeaders:false,quoteColumns:{id:true}};
assert.equal(new TextDecoder().decode(await mergeBook.csv.writeBuffer({formatterOptions:hiddenHeaders})),'"x",x\n"x",x');
mergeSheet.getCell('A1').font={bold:true};
mergeSheet.duplicateRow(2,1,true);
assert.equal(mergeSheet.getCell('B3').value,'x');
assert.equal(mergeSheet.getCell('B3').isMerged,false);
assert.equal(mergeSheet.getCell('B3').font.bold,true);
assert.equal(mergeSheet.findCell('B2'),undefined);
const visited=[];
assert.throws(()=>mergeSheet.eachRow({maxMergedCells:2},()=>{}),/merged cell limit/i);
mergeSheet.eachRow({maxMergedCells:3},r=>r.eachCell(c=>visited.push(c.address)));
assert.equal(visited.join(','),'A1,B1,A2,B2,A3,B3');
const seenColumn=[];
mergeSheet.getColumn(4).eachCell(c=>seenColumn.push(c.address));
assert.equal(seenColumn.join(','),'D1,D2,D3');
const live=mergeBook.addWorksheet('Live');
live.getCell('A1').value=1;
live.getCell('C1').value=3;
live.getCell('A4').value=4;
const walk=[];
live.eachRow(r=>r.eachCell(c=>{
  walk.push(c.address);
  if(c.address==='A1'){
    live.getCell('B1').value=2;
    live.getCell('B2').value=3;
    live.getCell('A5').value=5;
  }
}));
assert.equal(walk.join(','),'A1,B1,C1,B2,A4');
const literalTsv=await new browser.ExcelTS.Workbook().csv.read((async function*(){yield '"李"\t{"formula":'; yield '"6*7","result":42}';})(),{parserOptions:{delimiter:'\t',quote:false},map:(v,i)=>i===1?JSON.parse(v):v});
assert.equal(literalTsv.getCell('A1').value,'"李"');
assert.equal(literalTsv.getCell('B1').result,42);
const imported=await book.csv.read((async function*(){yield 'x,y\n1,true';})());
assert.equal(imported.getCell('B2').value,true);
await assert.rejects(book.csv.readFile('unused.csv'), /requires Node/);
await assert.rejects(book.csv.writeFile('unused.csv'), /requires Node/);
assert.equal(new TextDecoder().decode(await book.csv.writeBuffer({encoding:'utf16le'})),'browser,https://example.org');
const dates=new browser.ExcelTS.Workbook();
await dates.csv.read((async function*(){ yield '2024-02-29 12:03:00 +0000'; })(),{dateFormats:['YYYY-MM-DD HH:mm:ss ZZ']});
assert.equal(new TextDecoder().decode(await dates.csv.writeBuffer({dateUTC:true,dateFormat:'D MMMM YYYY h:mm a ZZ'})), '29 February 2024 12:03 pm +0000');
console.log(process.argv[2], 'passed without Node globals');
JS
set -- browser.js node_modules/excelts/dist/excelts.js node_modules/excelts/dist/excelts.min.js
for script do
  node smoke-browser.mjs "$script"
done

# Optional real browser check with a fresh profile and only local test assets.
if [ -n "${EXCELTS_CHROMIUM:-}" ]; then
  cp "$root/test/browser.html" .
  python3 "$root/test/browser.py" "$@"
fi

# Optional local pilot. Preserve only the exact tarball that passed the checks.
if [ -n "${EXCELTS_PACK_OUT:-}" ]; then
  node --input-type=module - "$archive" "$EXCELTS_PACK_OUT" "$root" <<'JS'
import {copyFileSync, constants} from 'node:fs';
import {resolve} from 'node:path';
const [, , archive, path, root]=process.argv;
const target=resolve(root,path);
copyFileSync(archive,target,constants.COPYFILE_EXCL);
console.log('Saved verified local package',target);
JS
fi
