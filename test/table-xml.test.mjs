import test from 'node:test';
import assert from 'node:assert/strict';
import { tableXml, readTable } from '../dist/xlsx/table.js';
import { parseXml as parse } from '../dist/xlsx/reader/xml.js';
import { Budget } from '../dist/xlsx/reader/budget.js';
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
  const xml = tableXml(table, 4);
  assert.match(xml, /displayName="Sales &amp; Returns"/);
  assert.deepEqual(readTable(parseXml(xml)), {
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

test('table import rejects unsupported icon filter criteria', () => {
  const table = {
    name: 'T',
    displayName: 'T',
    tableRef: 'A1',
    headerRow: true,
    totalsRow: false,
    columns: [{ name: 'A' }],
    style: {},
  };
  const xml = tableXml(table, 1).replace(
    /<filterColumn [^>]+\/>/,
    '<filterColumn colId="0"><iconFilter/></filterColumn>',
  );
  assert.throws(() => readTable(parseXml(xml)), /UNSUPPORTED/);
});

test('the table part reader rejects unsupported theme names before returning metadata', () => {
  const table = {
    name: 'Items',
    displayName: 'Items',
    tableRef: 'A1:A2',
    headerRow: true,
    totalsRow: false,
    columns: [{ name: 'Item' }],
    style: { theme: 'TableStyleDark1' },
  };
  const xml = tableXml(table, 1);
  for (const invalid of [
    'TableStyleLight0',
    'TableStyleDark12',
    'TableStyleMedium29',
    'TableStyleLight22',
    'TableStyleLight01',
    'Custom',
  ]) {
    assert.throws(
      () => readTable(parseXml(xml.replace('TableStyleDark1', invalid))),
      /UNSUPPORTED/,
    );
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
  const xml = tableXml(table, 1);
  assert.match(
    xml,
    /<calculatedColumnFormula array="1">IF\(1&lt;2,"&amp; _x005F_x0041_",0\)<\/calculatedColumnFormula><totalsRowFormula>/,
  );
  const parsed = readTable(parseXml(xml));
  assert.deepEqual(parsed.columns[0], { ...table.columns[0], filterButton: false });
  assert.equal(tableXml(parsed, 1), xml);
});

test('malformed or duplicate table formulas cannot shadow the original', () => {
  const part = '<calculatedColumnFormula>1</calculatedColumnFormula>';
  const total = '<totalsRowFormula>2</totalsRowFormula>';
  for (const body of [
    part + part,
    total + total,
    total + part,
    part.replace('>1', ' array="yes">1'),
    part.replace('>1', '><t>1</t>'),
    part.replace('>1', ' xmlns="urn:x">1'),
  ]) {
    const xml =
      '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="Test" ref="A1:A2"><tableColumns><tableColumn name="Item">' +
      body +
      '</tableColumn></tableColumns></table>';
    assert.throws(() => readTable(parseXml(xml)), { name: 'XlsxReadError' });
  }
});
