import { isTableTheme, type TableMetadata, type TableColumnProperties } from '../core/table.js';
import { Range } from '../core/range.js';
import { child, children, type XmlNode } from './reader/node.js';
import { invalid } from './reader/budget.js';
import { declaration, spreadsheet, decodeText, escapeText, escapeAttribute } from './xml.js';

function attrs(values: Record<string, string | number | null | undefined>): string {
  return Object.entries(values)
    .filter(([, v]) => v != null)
    .map(([key, value]) => ` ${key}="${escapeAttribute(String(value))}"`)
    .join('');
}
const flags = ['showFirstColumn', 'showLastColumn', 'showRowStripes', 'showColumnStripes'] as const;

export function tableXml(table: TableMetadata, id: number): string {
  const { name, displayName, tableRef: ref, headerRow, totalsRow, style, columns } = table;
  const range = Range.parse(ref);
  const filterRange = new Range(
    range.top,
    range.left,
    range.bottom - Number(totalsRow),
    range.right,
  );
  const filter = headerRow
    ? `<autoFilter ref="${filterRange.range}">${columns.map((column, i) => `<filterColumn colId="${i}" hiddenButton="${+!column.filterButton}"/>`).join('')}</autoFilter>`
    : '';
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
    return `<tableColumn${attrs({ id: index + 1, name, totalsRowLabel, totalsRowFunction })}>${calculated}${custom}</tableColumn>`;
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
export function readTable(node: XmlNode): TableMetadata {
  const range = Range.parse(node.attrs.ref ?? invalid());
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
  const buttons = new Map<number, boolean>();
  if (filter) {
    for (const column of filter.children) {
      if (column.uri !== filter.uri || column.name !== 'filterColumn' || column.children.length)
        invalid('UNSUPPORTED');
      const id = Number(column.attrs.colId);
      if (!Number.isInteger(id) || id < 0 || id >= fields.length || buttons.has(id)) invalid();
      buttons.set(id, !flag(column.attrs.hiddenButton) && flag(column.attrs.showButton, true));
    }
  }
  const columns = fields.map((column, i): TableColumnProperties => {
    const { name, totalsRowLabel, totalsRowFunction } = column.attrs;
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
      filterButton: buttons.get(i) ?? Boolean(filter),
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
