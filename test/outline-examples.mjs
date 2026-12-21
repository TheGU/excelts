// ExcelJS 4.4.0 README, Conditional Formatting and Outline Levels.
export const formula = 'MOD(ROW()+COLUMN(),2)=0';
export function addOutlineExamples(sheet, populated = false) {
  sheet.columns = [
    { header: 'Id', key: 'id', width: 10 },
    { header: 'Name', key: 'name', width: 32 },
    { header: 'D.O.B.', key: 'DOB', width: 10, outlineLevel: 1 },
  ];
  const column = sheet.getColumn(3);
  const initial = column.outlineLevel;
  column.outlineLevel = 1;
  const row = sheet.getRow(3);
  row.outlineLevel = 1;
  sheet.properties.outlineLevelCol = 1;
  sheet.properties.outlineLevelRow = 1;
  column.outlineLevel = 1;
  const before = column.collapsed;
  sheet.properties.outlineLevelCol = 2;
  const after = column.collapsed;
  sheet.properties.outlineProperties = { summaryBelow: false, summaryRight: false };
  if (populated) sheet.getCell('C3').value = 42;
  sheet.addConditionalFormatting({
    ref: 'A1:E7',
    rules: [
      {
        type: 'expression',
        formulae: [formula],
        style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FF00FF00' } } },
      },
    ],
  });
  return { initial, before, after };
}
