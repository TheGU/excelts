import { maxSortKeys, sortMethod, type SortState } from '../core/sort.js';
import { invalid } from './reader/budget.js';
import { readFlag, type XmlNode } from './reader/node.js';
import { decodeText, escapeAttribute } from './xml.js';

export function readSortState(node: XmlNode): SortState {
  const { ref, columnSort, caseSensitive, sortMethod: method } = node.attrs;
  if (node.text.trim() || node.children.length > maxSortKeys) invalid();
  const state: SortState = { ref: ref ?? invalid(), conditions: [] };
  if (columnSort !== undefined) state.columnSort = readFlag(columnSort);
  if (caseSensitive !== undefined) state.caseSensitive = readFlag(caseSensitive);
  if (method !== undefined) state.sortMethod = sortMethod(method);
  for (const item of node.children) {
    if (
      item.uri !== node.uri ||
      item.name !== 'sortCondition' ||
      item.text.trim() ||
      item.children.length
    )
      invalid('UNSUPPORTED');
    const { ref, descending, sortBy, customList, dxfId, iconSet, iconId } = item.attrs;
    if (
      (sortBy !== undefined && sortBy !== 'value') ||
      dxfId !== undefined ||
      iconSet !== undefined ||
      iconId !== undefined
    )
      invalid('UNSUPPORTED');
    state.conditions.push({
      ref: ref ?? invalid(),
      ...(descending !== undefined && { descending: readFlag(descending) }),
      ...(sortBy !== undefined && { sortBy }),
      ...(customList !== undefined && { customList: decodeText(customList) }),
    });
  }
  return state;
}

function attr(name: string, value: string | boolean | undefined): string {
  if (value === undefined) return '';
  return (
    ' ' + name + '="' + (typeof value === 'boolean' ? Number(value) : escapeAttribute(value)) + '"'
  );
}

export function sortStateXml({
  ref,
  columnSort,
  caseSensitive,
  sortMethod,
  conditions,
}: SortState): string {
  const keys = conditions
    .map(
      ({ ref, descending, sortBy, customList }) =>
        `<sortCondition ref="${ref}"${attr('descending', descending)}${attr('sortBy', sortBy)}${attr('customList', customList)}/>`,
    )
    .join('');
  return `<sortState ref="${ref}"${attr('columnSort', columnSort)}${attr('caseSensitive', caseSensitive)}${attr('sortMethod', sortMethod)}>${keys}</sortState>`;
}
