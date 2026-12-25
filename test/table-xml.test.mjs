import test from 'node:test';
import assert from 'node:assert/strict';
import { Styles } from '../lib/xlsx/styles.js';
import { tableXml, readTable } from '../lib/xlsx/table.js';
import { parseXml as parse } from '../lib/xlsx/reader/xml.js';
import { Budget } from '../lib/xlsx/reader/budget.js';
const parseXml = (source) => parse(new TextEncoder().encode(source), new Budget());

test('table part preserves names, range, totals and style', () => {
  const table = {
    name: 'Sales',
    displayName: 'Sales & Returns',
    tableRef: 'A1:B3',
    headerRow: true,
    totalsRow: true,
    columns: [
      { name: 'Product', filterButton: false },
      {
        name: 'Total',
        filterButton: true,
        totalsRowFunction: 'custom',
        totalsRowFormula: 'SUBTOTAL(109,[Total])',
      },
    ],
    style: { theme: 'TableStyleMedium2', showRowStripes: true },
  };
  const xml = tableXml(table, 4, new Styles());
  assert.match(xml, /displayName="Sales &amp; Returns"/);
  assert.deepEqual(readTable(parseXml(xml), new Budget()), {
    ...table,
    style: {
      theme: 'TableStyleMedium2',
      showFirstColumn: false,
      showLastColumn: false,
      showRowStripes: true,
      showColumnStripes: false,
    },
  });
});

test('table import skips unsupported icon filter criteria', () => {
  const table = {
    name: 'T',
    displayName: 'T',
    tableRef: 'A1',
    headerRow: true,
    totalsRow: false,
    columns: [{ name: 'A' }],
    style: {},
  };
  const xml = tableXml(table, 1, new Styles()).replace(
    /<filterColumn [^>]+\/>/,
    '<filterColumn colId="0"><iconFilter/></filterColumn>',
  );
  assert.deepEqual(readTable(parseXml(xml), new Budget()).columns, [
    { name: 'A', filterButton: true },
  ]);
});

test('the table part reader reports no theme for names outside the built-in set', () => {
  const table = {
    name: 'Items',
    displayName: 'Items',
    tableRef: 'A1:A2',
    headerRow: true,
    totalsRow: false,
    columns: [{ name: 'Item' }],
    style: { theme: 'TableStyleDark1' },
  };
  const xml = tableXml(table, 1, new Styles());
  for (const invalid of [
    'TableStyleLight0',
    'TableStyleDark12',
    'TableStyleMedium29',
    'TableStyleLight22',
    'TableStyleLight01',
    'Custom',
  ]) {
    const parsed = readTable(parseXml(xml.replace('TableStyleDark1', invalid)), new Budget());
    assert.equal(parsed.style.theme, null, invalid);
    assert.deepEqual(parsed.columns, [{ name: 'Item', filterButton: false }]);
  }
});

test('calculated column formulas precede custom totals and escape the text once', () => {
  const table = {
    name: 'Items',
    displayName: 'Items',
    tableRef: 'A1:A3',
    headerRow: true,
    totalsRow: true,
    columns: [
      {
        name: 'Cost',
        calculatedColumnFormula: 'IF(1<2,"& _x0041_",0)',
        calculatedColumnFormulaIsArray: true,
        totalsRowFunction: 'custom',
        totalsRowFormula: 'SUM(Items[Cost])',
      },
    ],
    style: {},
  };
  const xml = tableXml(table, 1, new Styles());
  assert.match(
    xml,
    /<calculatedColumnFormula array="1">IF\(1&lt;2,"&amp; _x005F_x0041_",0\)<\/calculatedColumnFormula><totalsRowFormula>/,
  );
  const parsed = readTable(parseXml(xml), new Budget());
  assert.deepEqual(parsed.columns[0], { ...table.columns[0], filterButton: false });
  assert.equal(tableXml(parsed, 1, new Styles()), xml);
});

test('malformed or duplicate table formulas cannot shadow the original', () => {
  const part = '<calculatedColumnFormula>1</calculatedColumnFormula>';
  const total = '<totalsRowFormula>2</totalsRowFormula>';
  for (const [body, fields] of [
    [part + part.replace('1', '3'), { calculatedColumnFormula: '1' }],
    [total + total.replace('2', '3'), { totalsRowFormula: '2' }],
    [total + part, { calculatedColumnFormula: '1', totalsRowFormula: '2' }],
    [
      part.replace('>1', ' array="yes">1'),
      { calculatedColumnFormula: '1', calculatedColumnFormulaIsArray: false },
    ],
    [part.replace('>1', ' xmlns="urn:x">1'), {}],
  ]) {
    const xml =
      '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="Test" ref="A1:A2"><tableColumns><tableColumn name="Item">' +
      body +
      '</tableColumn></tableColumns></table>';
    assert.deepEqual(readTable(parseXml(xml), new Budget()).columns, [
      { name: 'Item', filterButton: false, ...fields },
    ]);
  }
});
