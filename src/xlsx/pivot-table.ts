import {
  checkPivotPlace,
  pivotLayout,
  rangeSource,
  sourceRange,
  type NewPivotTable,
  type PivotFunction,
} from '../core/pivot-table.js';
import type { KeptPart, KeptSlot, KeptXml } from '../core/preserved.js';
import { columnLabel } from '../core/address.js';
import { isDate } from '../core/date.js';
import { ValueType } from '../core/enums.js';
import type { Worksheet } from '../core/worksheet.js';
import type { WorkbookBase } from '../workbook.js';
import { escapeAttribute, officeRels, spreadsheet } from './xml.js';

// A pivot table is written as XlsxWriter writes one: the definition and a cache
// without records. The application calculates it when it opens the file.
const subtotals: Partial<Record<PivotFunction, string>> = {
  countNumbers: 'countNums',
  stdDevP: 'stdDevp',
  varP: 'varp',
};

interface Source {
  /** Equal sources share one cache. */
  key: string;
  /** The attributes of worksheetSource. */
  attributes: string;
  fields: readonly string[];
  records: number;
}

function header(sheet: Worksheet, row: number, col: number): string {
  const cell = sheet.findCell(row, col);
  // The rest of a merged area is empty in the file, although it shows the value of its first cell.
  if (cell?.type === ValueType.Merge)
    throw new Error(
      `Expected a header text in ${rangeName(sheet, row, col)}, which is covered by a merged cell`,
    );
  let value = cell?.value;
  if (value && typeof value === 'object' && !isDate(value)) {
    if ('richText' in value) value = value.richText.map((run) => run.text).join('');
    else if ('result' in value) value = value.result;
    else if ('text' in value) value = value.text;
  }
  if ((typeof value === 'string' && value) || typeof value === 'number') return String(value);
  throw new Error(`Expected a header text in ${rangeName(sheet, row, col)}`);
}
const rangeName = (sheet: Worksheet, row: number, col: number) =>
  `${sheet.name}!${columnLabel(col)}${row}`;

function rangeFields(book: WorkbookBase, text: string): Source {
  const { sheet: name, range } = sourceRange(text);
  const sheet = book.registeredWorksheets.find(
    (item) => item.name.toLowerCase() === name.toLowerCase(),
  );
  if (!sheet) throw new Error(`Unknown sheet of a pivot source: ${name}`);
  const seen = new Set<string>();
  const fields: string[] = [];
  for (let col = range.left; col <= range.right; col++) {
    const field = header(sheet, range.top, col);
    if (field.length > 255 || seen.has(field.toLowerCase()))
      throw new Error(
        `Expected a distinct header of up to 255 characters in ${rangeName(sheet, range.top, col)}`,
      );
    seen.add(field.toLowerCase());
    fields.push(field);
  }
  return {
    key: rangeSource(sheet.name.toLowerCase(), range),
    attributes: `ref="${range.range}" sheet="${escapeAttribute(sheet.name)}"`,
    fields,
    records: range.bottom - range.top,
  };
}

function tableFields(book: WorkbookBase, name: string): Source {
  const wanted = name.toLowerCase();
  for (const sheet of book.registeredWorksheets)
    for (const table of sheet.getTables()) {
      const { metadata } = table;
      if (![metadata.name, metadata.displayName].some((item) => item.toLowerCase() === wanted))
        continue;
      const { top, bottom } = table.range;
      const records = bottom - top + 1 - Number(metadata.headerRow) - Number(metadata.totalsRow);
      if (!metadata.headerRow || records < 1 || table.insertRow)
        throw new Error(`A pivot source table needs a header row and a data row: ${name}`);
      return {
        key: 'table ' + metadata.displayName.toLowerCase(),
        attributes: `name="${escapeAttribute(metadata.displayName)}"`,
        fields: metadata.columns.map((column) => column.name),
        records,
      };
    }
  throw new Error(`Unknown table of a pivot source: ${name}`);
}

function cachePart({ attributes, fields, records }: Source): KeptPart {
  const cacheFields = fields.map(
    (name) =>
      `<cacheField name="${escapeAttribute(name)}" numFmtId="0"><sharedItems/></cacheField>`,
  );
  return {
    kind: 'pivotCacheDefinition',
    content: [
      `<pivotCacheDefinition xmlns="${spreadsheet}" xmlns:r="${officeRels}" saveData="0" refreshOnLoad="1" createdVersion="3" refreshedVersion="3" minRefreshableVersion="3" recordCount="${records}"><cacheSource type="worksheet"><worksheetSource ${attributes}/></cacheSource><cacheFields count="${fields.length}">${cacheFields.join('')}</cacheFields></pivotCacheDefinition>`,
    ],
    relationships: [],
  };
}

const counted = (tag: string, items: readonly string[]) =>
  `<${tag} count="${items.length}">${items.join('')}</${tag}>`;

function tableXml(pivot: NewPivotTable, fields: readonly string[]): KeptXml {
  const indexes = new Map(fields.map((name, i) => [name.toLowerCase(), i]));
  const index = (name: string) => {
    const found = indexes.get(name.toLowerCase());
    if (found === undefined) throw new Error(`Unknown pivot field: ${name}`);
    return found;
  };
  const rows = pivot.rows.map(index),
    columns = pivot.columns.map(index),
    filters = pivot.filters.map(index);
  const { values, layout } = pivot;
  const axes = new Map<number, string>([
    ...rows.map((i) => [i, 'axisRow'] as const),
    ...columns.map((i) => [i, 'axisCol'] as const),
    ...filters.map((i) => [i, 'axisPage'] as const),
  ]);
  const summed = new Set(values.map((value) => index(value.field)));
  for (const { name } of values)
    if (indexes.has(name.toLowerCase()))
      throw new Error(`A value cannot have a field name: ${name}`);

  const form =
    layout === 'compact' ? '' : layout === 'outline' ? ' compact="0"' : ' compact="0" outline="0"';
  const pivotFields = fields.map((_, i) => {
    const axis = axes.get(i);
    const attributes =
      (axis ? ` axis="${axis}"` : '') +
      (summed.has(i) ? ' dataField="1"' : '') +
      form +
      ' showAll="0"';
    return axis
      ? `<pivotField${attributes}><items count="1"><item t="default"/></items></pivotField>`
      : `<pivotField${attributes}/>`;
  });
  const fieldList = (tag: string, list: readonly number[]) =>
    list.length
      ? counted(
          tag,
          list.map((x) => `<field x="${x}"/>`),
        )
      : '';

  // Without calculated cells, each axis lists only its total.
  const total = (tag: string, fielded: boolean) =>
    counted(tag, [fielded ? '<i t="grand"><x/></i>' : '<i/>']);
  const hasItems = rows.length || columns.length || values.length;
  const several = values.length > 1;
  const rowItems =
    hasItems && (!rows.length || pivot.columnGrandTotals) ? total('rowItems', rows.length > 0) : '';
  let colItems = '';
  if (hasItems && (!columns.length || pivot.rowGrandTotals))
    colItems = several
      ? counted(
          'colItems',
          values.map((_, i) => {
            const attributes = (columns.length ? ' t="grand"' : '') + (i ? ` i="${i}"` : '');
            return `<i${attributes}>${!columns.length && i ? `<x v="${i}"/>` : '<x/>'}</i>`;
          }),
        )
      : total('colItems', columns.length > 0);

  const { firstHeaderRow, firstDataRow, firstDataCol } = pivotLayout(pivot);
  const pages = filters.length ? ` rowPageCount="${filters.length}" colPageCount="1"` : '';
  const xml: (string | KeptSlot)[] = [
    `<pivotTableDefinition xmlns="${spreadsheet}" name="${escapeAttribute(pivot.name)}"`,
    { slot: 'cache', attribute: 'cacheId', id: 1 },
    ' applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="1" dataCaption="Values" updatedVersion="3" minRefreshableVersion="3" showCalcMbrs="0" useAutoFormatting="1"' +
      // Excel names the totals by the direction in which they add up.
      (pivot.columnGrandTotals ? '' : ' rowGrandTotals="0"') +
      (pivot.rowGrandTotals ? '' : ' colGrandTotals="0"') +
      ' itemPrintTitles="1" createdVersion="3" indent="0"' +
      (layout === 'compact'
        ? ' outline="1" outlineData="1"'
        : layout === 'outline'
          ? ' compact="0" outline="1" outlineData="1" compactData="0"'
          : ' compact="0" compactData="0"') +
      ` multipleFieldFilters="0"><location ref="${pivot.ref}" firstHeaderRow="${firstHeaderRow}" firstDataRow="${firstDataRow}" firstDataCol="${firstDataCol}"${pages}/>` +
      counted('pivotFields', pivotFields) +
      fieldList('rowFields', rows) +
      rowItems +
      // The names of several values form a column field of their own.
      fieldList('colFields', several ? [...columns, -2] : columns) +
      colItems +
      (filters.length
        ? counted(
            'pageFields',
            filters.map((i) => `<pageField fld="${i}" hier="-1"/>`),
          )
        : ''),
  ];
  if (values.length) {
    xml.push(`<dataFields count="${values.length}">`);
    for (const value of values) {
      const subtotal = subtotals[value.function] ?? value.function;
      xml.push(
        `<dataField name="${escapeAttribute(value.name)}" fld="${index(value.field)}"${value.function === 'sum' ? '' : ` subtotal="${subtotal}"`} baseField="0" baseItem="0"`,
      );
      if (value.numFmt !== undefined)
        xml.push({ slot: 'numberFormat', attribute: 'numFmtId', code: value.numFmt });
      xml.push('/>');
    }
    xml.push('</dataFields>');
  }
  const name = pivot.style === null ? '' : ` name="${pivot.style}"`;
  xml.push(
    `<pivotTableStyleInfo${name} showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/></pivotTableDefinition>`,
  );
  return xml;
}

/** The parts of the added pivot tables, by the sheet that shows them. Their
 * sources are read and checked here, before anything of the package is written. */
export function pivotParts(book: WorkbookBase): ReadonlyMap<Worksheet, readonly KeptPart[]> {
  const caches = new Map<string, KeptPart>();
  const result = new Map<Worksheet, KeptPart[]>();
  for (const sheet of book.registeredWorksheets) {
    const pivots = sheet.newPivotTables;
    const parts = pivots.map((pivot, i): KeptPart => {
      checkPivotPlace(sheet, pivot, pivots.slice(0, i));
      const source =
        typeof pivot.source === 'string'
          ? rangeFields(book, pivot.source)
          : tableFields(book, pivot.source.table);
      let cache = caches.get(source.key);
      if (!cache) caches.set(source.key, (cache = cachePart(source)));
      return {
        kind: 'pivotTable',
        content: tableXml(pivot, source.fields),
        relationships: [{ id: 'rId1', target: cache }],
      };
    });
    if (parts.length) result.set(sheet, parts);
  }
  return result;
}
