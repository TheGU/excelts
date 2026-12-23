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

const expression: Excel.ExpressionRuleType = {
  type: 'expression',
  priority: 1,
  formulae: ['A1>1'],
  style: { font: { bold: true } },
};
const bar: Excel.DataBarRuleType = {
  type: 'dataBar',
  priority: 2,
  cfvo: [
    { type: 'num', value: 0 },
    { type: 'num', value: 80 },
  ],
};
const flags: Excel.ConditionalFormattingOptions = {
  ref: 'D1:D4',
  rules: [
    { type: 'expression', formulae: [false], priority: 8 },
    { type: 'cellIs', operator: 'equal', formulae: [true], priority: 9 },
    { type: 'cellIs', operator: 'between', formulae: [false, true], priority: 10 },
  ],
};
worksheet.addConditionalFormatting(flags);
worksheet.removeConditionalFormatting(
  (
    item: Excel.ConditionalFormattingOptions,
    index: number,
    groups: Excel.ConditionalFormattingOptions[],
  ) => groups[index] === item,
);
worksheet.removeConditionalFormatting(
  (item: Excel.ConditionalFormattingOptions) => item.rules.length,
);
worksheet.removeConditionalFormatting((item: Excel.ConditionalFormattingOptions) => item.ref);
worksheet.removeConditionalFormatting(null);
const group: Excel.ConditionalFormattingOptions = { ref: 'A1', rules: [expression] };
worksheet.addConditionalFormatting(group);
group.ref = 'A1:A10';
group.rules.push(bar);
expression.priority = 3;
expression.formulae![0] = 'A1>2';
expression.style!.font!.italic = true;
bar.gradient = false;
bar.cfvo![1]!.value = 90;
const icons: Excel.IconSetRuleType = { type: 'iconSet', priority: 4 };
icons.reverse = true;
const scale: Excel.ColorScaleRuleType = {
  type: 'colorScale',
  priority: 5,
  color: [{ theme: 1 }, { theme: 2 }],
};
scale.color![1]!.theme = 3;

const compare: Excel.CellIsRuleType = {
  type: 'cellIs',
  priority: 6,
  operator: 'between',
  formulae: [1, 5],
};
const rank: Excel.Top10RuleType = {
  type: 'top10',
  priority: 7,
  rank: 10,
  percent: true,
  bottom: false,
};
const average: Excel.AboveAverageRuleType = {
  type: 'aboveAverage',
  priority: 8,
  aboveAverage: true,
};
const search: Excel.ContainsTextRuleType = {
  type: 'containsText',
  priority: 9,
  operator: 'containsText',
  text: 'Open',
};
const period: Excel.TimePeriodRuleType = {
  type: 'timePeriod',
  priority: 10,
  timePeriod: 'thisMonth',
};
worksheet.addConditionalFormatting({
  ref: 'B2:B20',
  rules: [compare, rank, average, search, period],
});
compare.formulae![1] = 8;
rank.bottom = true;
average.aboveAverage = false;
search.text = 'Paid';
period.timePeriod = 'nextMonth';

const stops: Excel.Cvfo[] = [0, 33, 67].map((value) => ({ type: 'percent', value }));
const lights: Excel.IconSetRuleType = {
  type: 'iconSet',
  priority: 11,
  iconSet: '3TrafficLights1',
  cfvo: stops,
};
const colors: Excel.ColorScaleRuleType = {
  type: 'colorScale',
  priority: 12,
  cfvo: stops,
  color: [{ argb: 'FFFF0000' }, { theme: 3 }, { argb: 'FF00AA00' }],
};
worksheet.addConditionalFormatting({ ref: 'C2:C9', rules: [lights, colors] });
lights.showValue = false;
lights.reverse = true;
stops[1]!.value = 45;

const peer = workbook.addWorksheet('Peer');
peer.getCell('C1').value = 1;
peer.getCell('C1').style = expression.style!;
peer.addConditionalFormatting({ ref: 'A1', rules: [expression] });
peer.addConditionalFormatting({ ref: 'D1', rules: [{ ...expression }] });
const formattingCopy = new Excel.Workbook();
formattingCopy.model = structuredClone(workbook.model);
const formattedBytes: Excel.Buffer = await formattingCopy.xlsx.writeBuffer();
void formattedBytes;
