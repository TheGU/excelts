// Keep each ExcelJS 4.4.0 Value Types snippet in distinct cells.
export const values = [
  ['A1', null, 'Null'],
  ['A2', 5, 'Number'],
  ['A3', 3.14159, 'Number'],
  ['A4', 'Hello, World!', 'String'],
  ['A5', new Date(2017, 2, 15), 'Date'],
  [
    'A6',
    { text: 'www.mylink.com', hyperlink: 'http://www.mylink.com', tooltip: 'www.mylink.com' },
    'Hyperlink',
  ],
  ['A7', { text: 'Sheet2', hyperlink: "#'Sheet2'!A1" }, 'Hyperlink'],
  ['A8', { text: 'Price', hyperlink: '#Item.Price' }, 'Hyperlink'],
  ['A9', true, 'Boolean'],
  ['A10', false, 'Boolean'],
  ['A11', { text: 'Price on sheet', hyperlink: '#Sheet2!Item.Price' }, 'Hyperlink'],
  ['A12', { text: 'Local', hyperlink: "#'Sheet2'!東京_円" }, 'Hyperlink'],
];
export const errors = ['#N/A', '#VALUE!', '#REF!', '#NAME?', '#DIV/0!', '#NULL!', '#NUM!'];
export function addValueExamples(book) {
  const sheet = book.addWorksheet('Values');
  sheet.getCell('A1').value = 'Remove me';
  for (const [ref, value] of values) sheet.getCell(ref).value = structuredClone(value);
  for (const [index, error] of errors.entries()) sheet.getCell('B' + (index + 1)).value = { error };
  const target = book.addWorksheet('Sheet2').getCell('A1');
  target.value = 5;
  target.name = 'Item.Price';
  return sheet;
}
