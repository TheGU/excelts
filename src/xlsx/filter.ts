import type { Worksheet } from '../core/worksheet.js';
import {
  filterRange,
  filterCriteria,
  filterOperator,
  filterCalendar,
  filterGrouping,
  dateUnits,
  type DateGroup,
  type FilterValues,
  type FilterColumn,
} from '../core/filter.js';
import { invalid } from './reader/budget.js';
import { child, type XmlNode } from './reader/node.js';
import { decodeText, escapeAttribute } from './xml.js';

function flag(value: string): boolean {
  if (value === '1' || value === 'true') return true;
  if (value === '0' || value === 'false') return false;
  return invalid();
}

function dateField(value: string): number {
  if (!/^\d+$/.test(value)) invalid();
  return Number(value);
}

function readDateGroup({ attrs }: XmlNode): DateGroup {
  const group: DateGroup = {
    dateTimeGrouping: filterGrouping(attrs.dateTimeGrouping ?? invalid()),
    year: dateField(attrs.year ?? invalid()),
  };
  for (const unit of dateUnits) {
    if (unit !== 'year' && attrs[unit] !== undefined) group[unit] = dateField(attrs[unit]);
  }
  return group;
}

function readList(filters: XmlNode): FilterValues {
  const result: FilterValues = { values: [] };
  const { blank, calendarType } = filters.attrs;
  if (blank !== undefined) result.blank = flag(blank);
  if (calendarType !== undefined) result.calendarType = filterCalendar(calendarType);
  for (const item of filters.children) {
    if (item.uri !== filters.uri || item.children.length || item.text.trim())
      invalid('UNSUPPORTED');
    if (item.name === 'filter') result.values.push(decodeText(item.attrs.val ?? invalid()));
    else if (item.name === 'dateGroupItem') (result.dateGroups ??= []).push(readDateGroup(item));
    else invalid('UNSUPPORTED');
  }
  return result;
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
  column.filters = readList(filters);
  return column;
}

function boolAttr(key: string, value: boolean | undefined): string {
  return value === undefined ? '' : ` ${key}="${Number(value)}"`;
}

function dateGroupXml(group: DateGroup): string {
  let fields = '';
  for (const unit of dateUnits) {
    if (group[unit] !== undefined) fields += ` ${unit}="${group[unit]}"`;
  }
  return `<dateGroupItem${fields} dateTimeGrouping="${group.dateTimeGrouping}"/>`;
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
  const calendar =
    filters.calendarType === undefined ? '' : ` calendarType="${filters.calendarType}"`;
  const groups = filters.dateGroups?.map(dateGroupXml).join('') ?? '';
  return `${start}><filters${boolAttr('blank', filters.blank)}${calendar}>${values}${groups}</filters></filterColumn>`;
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
