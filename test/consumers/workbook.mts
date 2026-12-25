import * as Excel from 'exceljs';

const workbook: Excel.Workbook = new Excel.Workbook();
workbook.creator = 'Me';
workbook.lastModifiedBy = 'Her';
workbook.created = new Date(1985, 8, 30);
workbook.modified = new Date();
workbook.lastPrinted = new Date(2016, 9, 27);
function setCalendar(
  owner: Excel.Workbook | Excel.stream.xlsx.WorkbookReader | Excel.stream.xlsx.WorkbookWriter,
  properties: Excel.WorkbookProperties,
) {
  owner.properties = properties;
}
setCalendar(workbook, { date1904: false });
workbook.properties.date1904 = true;
workbook.calcProperties.fullCalcOnLoad = true;
workbook.views = [
  {
    x: 0,
    y: 0,
    width: 10000,
    height: 20000,
    firstSheet: 0,
    activeTab: 1,
    visibility: 'visible',
  },
];

const basicSheet: Excel.Worksheet = workbook.addWorksheet('Basic Sheet');
const coloredSheet: Excel.Worksheet = workbook.addWorksheet('Colored Sheet', {
  properties: { tabColor: { argb: 'FFFF0000' } },
});
const gridSheet: Excel.Worksheet = workbook.addWorksheet('Grid Sheet', {
  views: [{ showGridLines: false }],
});
const frozenSheet: Excel.Worksheet = workbook.addWorksheet('Frozen Sheet', {
  views: [{ state: 'frozen', xSplit: 1, ySplit: 1 }],
});
const headerSheet: Excel.Worksheet = workbook.addWorksheet('Header Sheet', {
  headerFooter: { firstHeader: 'Hello Exceljs', firstFooter: 'Hello World' },
});
const pageSheet: Excel.Worksheet = workbook.addWorksheet('Page Sheet', {
  pageSetup: { paperSize: 9, orientation: 'landscape' },
});

const removedSheet: Excel.Worksheet = workbook.addWorksheet('Removed Sheet');
workbook.removeWorksheet(removedSheet.id);

workbook.eachSheet((worksheet: Excel.Worksheet, sheetId: number) => {
  void [worksheet.name, sheetId];
});
const byName: Excel.Worksheet | undefined = workbook.getWorksheet('Basic Sheet');
const byId: Excel.Worksheet | undefined = workbook.getWorksheet(1);
const firstWorksheet: Excel.Worksheet | undefined = workbook.worksheets[0];
if (byName !== undefined) byName.state = 'visible';
if (byId !== undefined) byId.state = 'hidden';
if (firstWorksheet !== undefined) firstWorksheet.state = 'veryHidden';

const propertySheet: Excel.Worksheet = workbook.addWorksheet('Property Sheet', {
  properties: { tabColor: { argb: 'FF00FF00' } },
});
const assignedProperties: Excel.WorksheetProperties = { ...propertySheet.properties };
propertySheet.properties = assignedProperties;
const propertyPeer = workbook.addWorksheet('Property Peer');
propertyPeer.properties = assignedProperties;
assignedProperties.outlineProperties = { summaryBelow: false, summaryRight: true };
if (assignedProperties.tabColor)
  propertyPeer.getCell('A1').font = { color: assignedProperties.tabColor };
const sharedDate = new Date('2022-01-01T08:30:00Z');
workbook.created = workbook.modified = workbook.lastPrinted = sharedDate;
propertySheet.getCell('A1').value = sharedDate;
const sharedWindow: Excel.WorkbookView = workbook.views[0]!;
workbook.views = [sharedWindow, sharedWindow, { ...sharedWindow }];
const propertyCopy = new Excel.Workbook();
propertyCopy.model = structuredClone(workbook.model);
propertyCopy.created.setUTCFullYear(2025);
propertyCopy.views[0]!.activeTab = 0;
propertyCopy.getWorksheet('Property Peer')!.properties.defaultRowHeight = 28;
if (assignedProperties.tabColor) assignedProperties.tabColor.argb = 'FF336699';
propertySheet.properties.outlineLevelCol = 2;
propertySheet.properties.defaultRowHeight = 15;
propertySheet.properties.outlineLevelRow = 3;
propertySheet.properties.defaultColWidth = 12.25;
propertySheet.properties.dyDescent = 0.25;
const descent: number = propertySheet.properties.dyDescent;
void descent;

const workbookWriter: Excel.stream.xlsx.WorkbookWriter = new Excel.stream.xlsx.WorkbookWriter({});
const worksheetWriter = workbookWriter.addWorksheet('Stream Sheet', {
  properties: { outlineLevelCol: 1 },
});

void [coloredSheet, gridSheet, frozenSheet, headerSheet, pageSheet, worksheetWriter];

// Workbook window settings often come from application configuration.
declare const configuredVisibility: string;
const configuredWindow: Excel.WorkbookView = workbook.views[0]!;
configuredWindow.visibility = configuredVisibility;
workbook.views[0]!.visibility = configuredVisibility;

// ExcelJS types themes as an array even though the buffered reader returns a record.
const importedThemes: unknown = workbook.model.themes;
if (importedThemes && typeof importedThemes === 'object' && 'theme1' in importedThemes) {
  const themeXml = importedThemes.theme1;
  if (typeof themeXml === 'string' && themeXml.includes('themeFamily')) workbook.clearThemes();
}

// Written buffers go straight to DOM APIs.
void new Blob([await workbook.xlsx.writeBuffer()]);
void new Response(await workbook.xlsx.writeBuffer());

// Results annotated with the library's own type still fit DOM and Node calls.
const annotated: Excel.Buffer = await new Excel.Workbook().xlsx.writeBuffer();
void [new Blob([annotated]), new Response(annotated), Buffer.from(annotated)];
await new Excel.Workbook().xlsx.load(annotated);
