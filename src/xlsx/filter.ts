import type { Worksheet } from '../core/worksheet.js';
import { filterRange, filterCriteria, filterOperator, type FilterColumn } from '../core/filter.js';
import { invalid } from './reader/budget.js';
import { child, type XmlNode } from './reader/node.js';
import { decodeText, escapeAttribute } from './xml.js';

function flag(value: string): boolean {
  if (value === '1' || value === 'true') return true;
  if (value === '0' || value === 'false') return false;
  return invalid();
}

export function readFilterColumn(node: XmlNode, uri: string): FilterColumn {
  if (node.uri !== uri || node.name !== 'filterColumn' || node.text.trim()) invalid('UNSUPPORTED');
  const { colId, hiddenButton, showButton } = node.attrs;
  if (!colId || !/^\d+$/.test(colId)) invalid();
  const column: FilterColumn = { colId: Number(colId) };
  if (hiddenButton !== undefined) column.hiddenButton = flag(hiddenButton);
  if (showButton !== undefined) column.showButton = flag(showButton);
  if (!node.children.length) return column;
  if (node.children.length !== 1) invalid('UNSUPPORTED');
  const custom = child(node, 'customFilters');
  if (custom) {
    if (custom.text.trim() || !custom.children.length || custom.children.length > 2) invalid();
    const rules = custom.children.map((item) => {
      if (
        item.name !== 'customFilter' ||
        item.uri !== uri ||
        item.children.length ||
        item.text.trim()
      )
        invalid('UNSUPPORTED');
      const { operator, val } = item.attrs;
      const value = decodeText(val ?? invalid());
      return operator === undefined ? { value } : { operator: filterOperator(operator), value };
    });
    column.customFilters = { rules };
    if (custom.attrs.and !== undefined) column.customFilters.and = flag(custom.attrs.and);
    return column;
  }
  const filters = child(node, 'filters');
  if (!filters || filters.text.trim()) invalid('UNSUPPORTED');
  const values = filters.children.map((item) => {
    if (item.uri !== uri || item.name !== 'filter' || item.children.length || item.text.trim())
      invalid('UNSUPPORTED');
    return decodeText(item.attrs.val ?? invalid());
  });
  column.filters = { values };
  if (filters.attrs.blank !== undefined) column.filters.blank = flag(filters.attrs.blank);
  return column;
}

function boolAttr(key: string, value: boolean | undefined): string {
  return value === undefined ? '' : ` ${key}="${Number(value)}"`;
}

export function filterColumnXml({
  colId,
  hiddenButton,
  showButton,
  filters,
  customFilters,
}: FilterColumn): string {
  const start = `<filterColumn colId="${colId}"${boolAttr('hiddenButton', hiddenButton)}${boolAttr('showButton', showButton)}`;
  if (customFilters) {
    const rules = customFilters.rules
      .map(({ operator, value }) => {
        const op = operator === undefined ? '' : ` operator="${operator}"`;
        return `<customFilter${op} val="${escapeAttribute(value)}"/>`;
      })
      .join('');
    return `${start}><customFilters${boolAttr('and', customFilters.and)}>${rules}</customFilters></filterColumn>`;
  }
  if (!filters) return start + '/>';
  const values = filters.values
    .map((value) => `<filter val="${escapeAttribute(value)}"/>`)
    .join('');
  return `${start}><filters${boolAttr('blank', filters.blank)}>${values}</filters></filterColumn>`;
}

export function captureFilter(sheet: Worksheet) {
  const { autoFilter } = sheet;
  if (!autoFilter) return { filterXml: '', filterMode: undefined };
  const ref = filterRange(autoFilter);
  const { columns, filterMode } = filterCriteria(sheet) ?? {};
  const start = `<autoFilter ref="${ref}"`;
  const filterXml = columns?.length
    ? `${start}>${columns.map(filterColumnXml).join('')}</autoFilter>`
    : start + '/>';
  return { filterXml, filterMode };
}
