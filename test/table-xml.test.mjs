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

test('table import rejects filter criteria', () => {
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
    '<filterColumn colId="0"><filters/></filterColumn>',
  );
  assert.throws(() => readTable(parseXml(xml)), /UNSUPPORTED/);
});
