import { implicitStyles } from './implicit-styles.js';
import { columnLabel } from '../core/address.js';
import { Range } from '../core/range.js';
import type { Row } from '../core/row.js';
import { protectionXml } from './protection.js';
import { conditionalXml } from './conditional-formatting.js';
import { colorXml } from './color.js';
import { recordFormulaGroup, formulaXml, type FormulaGroup } from './formulas.js';
import { validationsXml } from './validation.js';
import { pageSetup } from '../core/page-setup.js';
import { pageXml, breaksXml } from './page-setup.js';
import { sheetViewsXml } from './sheet-views.js';
import { headerFooterXml } from './header-footer.js';
import { captureFilter } from './filter.js';
import type { Axis } from '../core/axis.js';
import type { Cell } from '../core/cell.js';
import type { Worksheet } from '../core/worksheet.js';
import { declaration, spreadsheet, escapeText, escapeAttribute, officeRels } from './xml.js';
import { stringXml, type SharedStrings } from './shared-strings.js';

import type { Styles } from './styles.js';
import { dateSerial } from './date.js';

export interface ExportContext {
  links: string[];
  tableIds: string[];
  legacyId: string | undefined;
  drawingId: string | undefined;
  backgroundId: string | undefined;
  relationships: string[];
  strings: SharedStrings | undefined;
  registeredStringCount?: number;
  styles: Styles;
  date1904: boolean;
}

function cellXml(
  { address, valueSnapshot: value, styleSnapshot: style, note }: Cell,
  context: ExportContext,
  groups: ReadonlyMap<string, FormulaGroup>,
): string {
  const { strings, styles, date1904, links, relationships } = context;
  let formula = '';
  if (value && typeof value === 'object' && !(value instanceof Date)) {
    if ('formula' in value || 'sharedFormula' in value) {
      formula = formulaXml(address, value, groups);
      value = value.result ?? null;
    } else if ('hyperlink' in value) {
      const id = `rId${relationships.length + 1}`;
      const tip = value.tooltip === undefined ? '' : ` tooltip="${escapeAttribute(value.tooltip)}"`;
      const location = value.hyperlink.startsWith('#')
        ? ` location="${escapeAttribute(value.hyperlink)}"`
        : '';
      links.push(`<hyperlink ref="${address}" r:id="${id}"${location}${tip}/>`);
      // Relationship targets are URIs, not OOXML strings.
      const target = value.hyperlink
        .replaceAll('&', '&amp;')
        .replaceAll('"', '&quot;')
        .replaceAll('<', '&lt;')
        .replaceAll('>', '&gt;');
      relationships.push(
        `<Relationship Id="${id}" Type="${officeRels}/hyperlink" Target="${target}" TargetMode="External"/>`,
      );
      value = value.text;
    }
  }
  const index = styles.indexOf(style, value instanceof Date);
  const attrs = `r="${address}"` + (index ? ` s="${index}"` : '');
  if (value && typeof value === 'object' && 'sharedString' in value) {
    if (
      context.registeredStringCount === undefined ||
      value.sharedString >= context.registeredStringCount
    )
      throw new Error('Resolve shared string indexes before export');
    return `<c ${attrs} t="s"><v>${value.sharedString}</v></c>`;
  }
  if (value === null) {
    if (formula) return `<c ${attrs}>${formula}</c>`;
    return index || note !== undefined ? `<c ${attrs}/>` : '';
  }
  if (typeof value === 'object' && 'error' in value)
    return `<c ${attrs} t="e">${formula}<v>${value.error}</v></c>`;
  if (typeof value === 'string' && formula)
    return `<c ${attrs} t="str">${formula}<v>${escapeText(value)}</v></c>`;
  if (typeof value === 'string' || (typeof value === 'object' && 'richText' in value)) {
    if (!strings) return `<c ${attrs} t="inlineStr"><is>${stringXml(value)}</is></c>`;
    return `<c ${attrs} t="s"><v>${strings.indexOf(value)}</v></c>`;
  }
  if (typeof value === 'boolean') return `<c ${attrs} t="b">${formula}<v>${value ? 1 : 0}</v></c>`;
  const number = value instanceof Date ? dateSerial(value, date1904) : value;
  return `<c ${attrs}>${formula}<v>${number}</v></c>`;
}

function axisAttrs(axis: Axis & { readonly collapsed: boolean }): string {
  return (
    (axis.hidden ? ' hidden="1"' : '') +
    (axis.outlineLevel ? ` outlineLevel="${axis.outlineLevel}"` : '') +
    (axis.collapsed ? ' collapsed="1"' : '')
  );
}

// A direct link need not describe a rectangular merge. Count the allocated
// followers rather than enumerating the area between distant endpoints.
function documentGroups(sheet: Worksheet, rows: readonly Row[]) {
  const groups = new Map<string, FormulaGroup>();
  const links = new Map<Cell, { bottom: number; right: number; count: number } | null>();
  for (const row of rows) {
    for (const cell of row.allocatedCells()) {
      const master = cell.master;
      if (master === cell) {
        recordFormulaGroup(cell, groups);
        continue;
      }
      if (!cell.directMerge) continue;
      // A follower above or left of the master disqualifies the whole group.
      if (cell.row < master.row || cell.col < master.col) {
        links.set(master, null);
        continue;
      }
      let group = links.get(master);
      if (group === null) continue;
      if (!group) {
        group = { bottom: master.row, right: master.col, count: 1 };
        links.set(master, group);
      }
      group.count++;
      group.bottom = Math.max(group.bottom, cell.row);
      group.right = Math.max(group.right, cell.col);
    }
  }
  const merges = [...sheet.mergedRanges];
  if (!links.size) return { groups, merges };
  const tables = sheet.getTables().map((table) => table.range);
  for (const [master, group] of links) {
    if (!group) continue;
    const range = new Range(master.row, master.col, group.bottom, group.right);
    // Each address belongs to one cell. Equal counts prove full coverage.
    if (range.count === group.count && !tables.some((table) => table.intersects(range)))
      merges.push(range);
  }
  return { groups, merges };
}

// Worksheet XML covers the whole merge even when its master is blank.
function storedDimension(sheet: Worksheet, merges: readonly Range[]): string {
  const extent = sheet.dimensions;
  for (const { top, left, bottom, right } of merges) {
    if (top === bottom || left === right) extent.expand(top, left, bottom, right);
  }
  return extent.range;
}

export function worksheetStart(
  sheet: Worksheet,
  context: ExportContext,
  { fitToPage, filterMode }: ReturnType<typeof captureSheetSettings>,
  layout: { dimension: string; columnsXml?: string },
): string {
  const prefix = worksheetPreamble(sheet, fitToPage, filterMode, layout.dimension);
  const columns =
    layout.columnsXml ??
    columnsXml(sheet, context.styles, sheet.propertiesForExport.defaultColWidth);
  return prefix + columns + '<sheetData>';
}

// The streaming view opens before the final dimension and filter are known.
export function worksheetPreamble(
  sheet: Worksheet,
  fitToPage: boolean,
  filterMode?: boolean,
  dimension?: string,
) {
  const xml = [declaration, `<worksheet xmlns="${spreadsheet}" xmlns:r="${officeRels}">`];
  const props = sheet.propertiesForExport;
  const { tabColor, outlineProperties, defaultColWidth } = props;
  if (tabColor || outlineProperties || fitToPage || filterMode !== undefined) {
    xml.push(
      filterMode === undefined ? '<sheetPr>' : `<sheetPr filterMode="${Number(filterMode)}">`,
    );
    if (tabColor) xml.push(colorXml('tabColor', tabColor));
    if (outlineProperties)
      xml.push(
        `<outlinePr summaryBelow="${+outlineProperties.summaryBelow}" summaryRight="${+outlineProperties.summaryRight}"/>`,
      );
    if (fitToPage) xml.push('<pageSetUpPr fitToPage="1"/>');
    xml.push('</sheetPr>');
  }
  if (dimension !== undefined) xml.push(`<dimension ref="${dimension}"/>`);
  xml.push(sheetViewsXml(sheet.viewsForExport, props.showGridLines));
  const widthAttr = defaultColWidth === undefined ? '' : ` defaultColWidth="${defaultColWidth}"`;
  xml.push(
    `<sheetFormatPr defaultRowHeight="${props.defaultRowHeight}"${widthAttr} outlineLevelCol="${props.outlineLevelCol}" outlineLevelRow="${props.outlineLevelRow}" xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac" x14ac:dyDescent="${props.dyDescent}"/>`,
  );
  return xml.join('');
}

// A streaming worksheet records column styles in the same registry as its rows.
// Even an empty column list is final once the first row has been flushed.
export function columnsXml(
  sheet: Worksheet,
  styles: Styles,
  defaultColWidth: number | undefined,
): string {
  const columns: string[] = [];
  for (const column of sheet.storedColumns()) {
    if (column.isDefault && defaultColWidth === undefined) continue;
    const number = column.number;
    const width = column.width ?? (defaultColWidth === undefined ? 9 : undefined);
    const style = styles.indexOf(column.styleSnapshot, false);
    const attrs =
      axisAttrs(column) +
      (width === undefined ? '' : ` width="${width}" customWidth="1"`) +
      (style ? ` style="${style}"` : '');
    if (attrs) columns.push(`<col min="${number}" max="${number}"${attrs}/>`);
  }
  return columns.length ? `<cols>${columns.join('')}</cols>` : '';
}

function cellsXml(
  number: number,
  allocated: readonly Cell[],
  implicit: ReadonlyMap<number, number> | undefined,
  context: ExportContext,
  groups: ReadonlyMap<string, FormulaGroup>,
) {
  function stored(cell: Cell) {
    if (cell.master === cell) return cellXml(cell, context, groups);
    const index = context.styles.indexOf(cell.styleSnapshot, false);
    return index ? `<c r="${cell.address}" s="${index}"/>` : '';
  }
  if (!implicit) return allocated.map(stored).join('');
  const cells: string[] = [];
  let i = 0;
  for (const col of [...implicit.keys()].sort((a, b) => a - b)) {
    while (i < allocated.length && allocated[i]!.col < col) cells.push(stored(allocated[i++]!));
    cells.push(`<c r="${columnLabel(col)}${number}" s="${implicit.get(col)}"/>`);
  }
  while (i < allocated.length) cells.push(stored(allocated[i++]!));
  return cells.join('');
}

export function rowXml(
  row: Row,
  context: ExportContext,
  groups: ReadonlyMap<string, FormulaGroup>,
  preserveBlankCells = false,
  implicit?: ReadonlyMap<number, number>,
): string {
  const allocated = row.allocatedCells();
  const cells = cellsXml(row.number, allocated, implicit, context, groups);
  const height = row.height === undefined ? '' : ` ht="${row.height}" customHeight="1"`;
  const style = context.styles.indexOf(row.styleSnapshot, false);
  const attrs = height + axisAttrs(row) + (style ? ` s="${style}" customFormat="1"` : '');
  if (cells || attrs) return `<row r="${row.number}"${attrs}>${cells}</row>`;
  // Document output retains the row of a blank handle without writing
  // a cell. A bare row handle alone does not survive a second export.
  return preserveBlankCells && allocated.length ? `<row r="${row.number}"/>` : '';
}

export function captureSheetSettings(
  sheet: Worksheet,
  context: ExportContext,
  initialFit?: boolean,
) {
  const page = pageSetup(sheet.pageSetup, initialFit);
  return {
    background: sheet.backgroundForExport(),
    protectionXml: protectionXml(sheet.sheetProtection),
    ...captureFilter(sheet),
    validationsXml: validationsXml(sheet.dataValidations, context.date1904),
    rowBreaksXml: breaksXml(sheet.rowBreaks),
    fitToPage: page.fitToPage,
    pageXml: pageXml(page),
    headerFooterXml: headerFooterXml(sheet.headerFooter),
    conditionalFormattings: sheet.commitConditionalFormatting(),
  };
}

export function worksheetEnd(
  sheet: Worksheet,
  context: ExportContext,
  captured: ReturnType<typeof captureSheetSettings>,
  merges = sheet.mergedRanges,
): string {
  const xml = ['</sheetData>', captured.protectionXml, captured.filterXml];
  if (merges.length) {
    xml.push(`<mergeCells count="${merges.length}">`);
    for (const merge of merges) xml.push(`<mergeCell ref="${merge.range}"/>`);
    xml.push('</mergeCells>');
  }
  const conditional = conditionalXml(captured.conditionalFormattings, context.styles, sheet.id);
  xml.push(conditional.standard);
  xml.push(captured.validationsXml);
  if (context.links.length) xml.push('<hyperlinks>', context.links.join(''), '</hyperlinks>');
  xml.push(
    captured.pageXml,
    captured.headerFooterXml,
    captured.rowBreaksXml,
    context.drawingId ? `<drawing r:id="${context.drawingId}"/>` : '',
    context.legacyId ? `<legacyDrawing r:id="${context.legacyId}"/>` : '',
    context.backgroundId ? `<picture r:id="${context.backgroundId}"/>` : '',
    context.tableIds.length
      ? `<tableParts count="${context.tableIds.length}">${context.tableIds.map((id) => `<tablePart r:id="${id}"/>`).join('')}</tableParts>`
      : '',
    conditional.extensions,
    '</worksheet>',
  );
  return xml.join('');
}

// Merge the sorted streams without allocating row handles for released cells.
// Batch short markers so a full-height range does not retain a million strings.
function* documentRows(
  sheet: Worksheet,
  rows: readonly Row[],
  context: ExportContext,
  groups: ReadonlyMap<string, FormulaGroup>,
) {
  const projection = implicitStyles(sheet, context.styles);
  let index = 0;
  function stored(row: Row) {
    return rowXml(row, context, groups, true, projection.cells(row.number, row));
  }
  const batch: string[] = [];
  for (const { start, end } of projection.spans) {
    for (let number = start; number <= end; number++) {
      while (index < rows.length && rows[index]!.number < number)
        batch.push(stored(rows[index++]!));
      if (rows[index]?.number === number)
        batch.push(stored(rows[index++]!) || `<row r="${number}"/>`);
      else {
        const cells = projection.cells(number, undefined);
        batch.push(
          cells
            ? `<row r="${number}">${cellsXml(number, [], cells, context, groups)}</row>`
            : `<row r="${number}"/>`,
        );
      }
      if (batch.length >= 4096) {
        yield batch.join('');
        batch.length = 0;
      }
    }
  }
  if (batch.length) yield batch.join('');
  while (index < rows.length) yield stored(rows[index++]!);
}

export function worksheetXml(sheet: Worksheet, context: ExportContext): string {
  const rows = sheet.allocatedRows();
  const { groups, merges } = documentGroups(sheet, rows);
  const captured = captureSheetSettings(sheet, context);
  return [
    worksheetStart(sheet, context, captured, { dimension: storedDimension(sheet, merges) }),
    ...documentRows(sheet, rows, context, groups),
    // Only the streaming writer emits a merge tag for a one-cell merge.
    worksheetEnd(
      sheet,
      context,
      captured,
      merges.filter((range) => range.count > 1),
    ),
  ].join('');
}
