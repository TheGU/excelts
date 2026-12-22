import type { FilterColumn } from '../core/filter.js';
import { filterColumnXml, readFilterColumn } from './filter.js';
import { isTableTheme, type TableMetadata, type TableColumnProperties } from '../core/table.js';
import { hasStyle, type CellStyle } from '../core/style.js';
import type { EditableStyle } from '../core/field-editor.js';
import type { Styles } from './styles.js';
import { Range } from '../core/range.js';
import { child, children, type XmlNode } from './reader/node.js';
import { type Budget, invalid } from './reader/budget.js';
import { declaration, spreadsheet, decodeText, escapeText, escapeAttribute } from './xml.js';

function attrs(values: Record<string, string | number | null | undefined>): string {
  return Object.entries(values)
    .filter(([, v]) => v != null)
    .map(([key, value]) => ` ${key}="${escapeAttribute(String(value))}"`)
    .join('');
}
const flags = ['showFirstColumn', 'showLastColumn', 'showRowStripes', 'showColumnStripes'] as const;

export function tableXml(table: TableMetadata, id: number, styles: Styles): string {
  const { name, displayName, tableRef: ref, headerRow, totalsRow, style, columns } = table;
  const range = Range.parse(ref);
  const filterRange = new Range(
    range.top,
    range.left,
    range.bottom - Number(totalsRow),
    range.right,
  );
  let filter = '';
  if (headerRow) {
    const buttons = columns.map(({ filterButton, filters, customFilters }, colId) =>
      filterColumnXml({
        colId,
        hiddenButton: !filterButton,
        ...(filters && { filters }),
        ...(customFilters && { customFilters }),
      }),
    );
    filter = `<autoFilter ref="${filterRange.range}">${buttons.join('')}</autoFilter>`;
  }
  const fields = columns.map((column, index) => {
    const { name, totalsRowLabel, totalsRowFunction, totalsRowFormula } = column;
    const { calculatedColumnFormula: formula, calculatedColumnFormulaIsArray: array } = column;
    const calculated =
      formula === undefined
        ? ''
        : `<calculatedColumnFormula${attrs({ array: array === undefined ? undefined : Number(array) })}>${escapeText(formula)}</calculatedColumnFormula>`;
    const custom =
      totalsRowFunction === 'custom' && totalsRowFormula
        ? `<totalsRowFormula>${escapeText(totalsRowFormula)}</totalsRowFormula>`
        : '';
    const dataDxfId =
      column.style && styles.useStyles && hasStyle(column.style)
        ? styles.differential(column.style)
        : undefined;
    return `<tableColumn${attrs({ id: index + 1, name, totalsRowLabel, totalsRowFunction, dataDxfId })}>${calculated}${custom}</tableColumn>`;
  });
  const settings = flags.map((key) => ` ${key}="${Number(style[key] ?? false)}"`).join('');
  return `${declaration}<table xmlns="${spreadsheet}"${attrs({ id, name, displayName, ref, headerRowCount: +headerRow, totalsRowCount: +totalsRow, totalsRowShown: +totalsRow })}>${filter}<tableColumns count="${fields.length}">${fields.join('')}</tableColumns><tableStyleInfo${attrs({ name: style.theme })}${settings}/></table>`;
}

function flag(value: string | undefined, fallback = false): boolean {
  if (value === undefined) return fallback;
  if (value === 'true' || value === '1') return true;
  if (value === 'false' || value === '0') return false;
  return invalid();
}

// ExcelJS uses dxfId for the table data format. The spreadsheet schema
// names it dataDxfId. A file may supply both only when they agree.
function columnStyle(
  column: XmlNode,
  styles: readonly CellStyle[],
  budget: Budget,
): EditableStyle | undefined {
  const { dxfId, dataDxfId } = column.attrs;
  const id = dataDxfId ?? dxfId;
  if (id === undefined) return;
  if (!/^\d+$/.test(id)) invalid();
  if (dxfId !== undefined && (!/^\d+$/.test(dxfId) || Number(dxfId) !== Number(id))) invalid();
  const style = styles[Number(id)] ?? invalid();
  // One differential can be referenced by thousands of editable columns.
  const stops = style.fill?.type === 'gradient' ? style.fill.stops.length : 0;
  budget.take('maxStyles', 1 + stops);
  // A table patch treats an own undefined property as an explicit clear.
  // Keep only supplied fields and isolate edits from other users of this ID.
  const fields = Object.entries(style).filter(([, value]) => value !== undefined);
  return structuredClone(Object.fromEntries(fields)) as EditableStyle;
}

export function readTable(
  node: XmlNode,
  budget: Budget,
  differentials: readonly CellStyle[] = [],
): TableMetadata {
  const range = Range.parse(node.attrs.ref ?? invalid());
  budget.take('maxTableCells', range.count);
  const name = decodeText(node.attrs.name ?? node.attrs.displayName ?? invalid());
  const displayName = decodeText(node.attrs.displayName ?? node.attrs.name ?? invalid());
  const headerRow = flag(node.attrs.headerRowCount, true),
    totalsRow = flag(node.attrs.totalsRowCount);
  const records = child(node, 'tableColumns') ?? invalid();
  const fields = children(records, 'tableColumn');
  if (
    fields.length !== range.right - range.left + 1 ||
    fields.length !== records.children.length ||
    (records.attrs.count !== undefined && Number(records.attrs.count) !== fields.length)
  )
    invalid();
  const filter = child(node, 'autoFilter');
  const criteria = new Map<number, FilterColumn>();
  if (filter) {
    for (const node of filter.children) {
      const column = readFilterColumn(node, filter.uri);
      if (column.colId >= fields.length || criteria.has(column.colId)) invalid();
      criteria.set(column.colId, column);
    }
  }
  const columns = fields.map((column, i): TableColumnProperties => {
    const { name, totalsRowLabel, totalsRowFunction } = column.attrs;
    const choice = criteria.get(i);
    const style = columnStyle(column, differentials, budget);
    const calculated = child(column, 'calculatedColumnFormula');
    const formula = child(column, 'totalsRowFormula');
    const expected = [calculated, formula].filter(Boolean);
    if (
      column.children.length !== expected.length ||
      column.children.some((n, index) => n !== expected[index] || n.children.length)
    )
      invalid('UNSUPPORTED');
    return {
      name: decodeText(name ?? invalid()),
      ...(style && { style }),
      filterButton: choice ? !choice.hiddenButton && choice.showButton !== false : Boolean(filter),
      ...(choice?.filters && { filters: choice.filters }),
      ...(choice?.customFilters && { customFilters: choice.customFilters }),
      ...(totalsRowLabel !== undefined && { totalsRowLabel: decodeText(totalsRowLabel) }),
      ...(totalsRowFunction && {
        totalsRowFunction: totalsRowFunction as NonNullable<
          TableColumnProperties['totalsRowFunction']
        >,
      }),
      ...(calculated && { calculatedColumnFormula: decodeText(calculated.text) }),
      ...(calculated?.attrs.array !== undefined && {
        calculatedColumnFormulaIsArray: flag(calculated.attrs.array),
      }),
      ...(formula && { totalsRowFormula: decodeText(formula.text) }),
    };
  });
  const info = child(node, 'tableStyleInfo');
  const theme = info?.attrs.name ?? null;
  if (!isTableTheme(theme)) invalid('UNSUPPORTED');
  const style = { theme, ...Object.fromEntries(flags.map((key) => [key, flag(info?.attrs[key])])) };
  return { name, displayName, tableRef: range.range, headerRow, totalsRow, columns, style };
}
