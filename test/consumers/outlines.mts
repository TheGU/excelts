import * as Excel from 'exceljs';

const workbook: Excel.Workbook = new Excel.Workbook();
const worksheet: Excel.Worksheet = workbook.addWorksheet('Outlines');

// Outline Levels examples from the ExcelJS 4.4.0 README.
worksheet.columns = [
  { header: 'Id', key: 'id', width: 10 },
  { header: 'Name', key: 'name', width: 32 },
  { header: 'D.O.B.', key: 'DOB', width: 10, outlineLevel: 1 },
];

worksheet.getColumn(3).outlineLevel = 1;
worksheet.getRow(3).outlineLevel = 1;

worksheet.properties.outlineLevelCol = 1;
worksheet.properties.outlineLevelRow = 1;

worksheet.properties.outlineLevelCol = 1;
worksheet.getColumn(3).outlineLevel = 1;
const initiallyCollapsed: boolean = worksheet.getColumn(3).collapsed;
worksheet.properties.outlineLevelCol = 2;
const collapsedAfterLevelChange: boolean = worksheet.getColumn(3).collapsed;
void initiallyCollapsed;
void collapsedAfterLevelChange;

worksheet.properties.outlineProperties = {
  summaryBelow: false,
  summaryRight: false,
};

worksheet.addConditionalFormatting({
  ref: 'A1:E7',
  rules: [
    {
      type: 'expression',
      priority: 1,
      formulae: ['MOD(ROW()+COLUMN(),2)=0'],
      style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FF00FF00' } } },
    },
  ],
});

void workbook;
