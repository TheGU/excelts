import { implicitStyles } from './implicit-styles.js';
import { columnLabel } from '../core/address.js';
import { Range } from '../core/range.js';
import type { Row } from '../core/row.js';
import { protectionXml } from './protection.js';
import { conditionalXml } from './conditional-formatting.js';
import { colorXml } from './color.js';
import { recordFormulaGroup, formulaXml, type FormulaGroup } from './formulas.js';
import { validationsXml } from './validation.js';
import { exportedPageSetup } from '../core/page-setup.js';
import { pageXml, breaksXml } from './page-setup.js';
import { sheetViewsXml } from './sheet-views.js';
import { ignoredErrorsXml } from './ignored-errors.js';
import { headerFooterXml } from './header-footer.js';
import { headerPictures, headerRelationship, type PlacedPicture } from './header-pictures.js';
import { captureHeaderFooter } from '../core/header-footer.js';
import { captureFilter } from './filter.js';
import type { Axis } from '../core/axis.js';
import type { Cell } from '../core/cell.js';
import { JsonValue } from '../core/value.js';
import type { Worksheet } from '../core/worksheet.js';
import { declaration, spreadsheet, escapeText, escapeAttribute, officeRels } from './xml.js';
import { stringXml, type SharedStrings } from './shared-strings.js';

import type { Styles } from './styles.js';
import type { CellImages } from './cell-images.js';
import { dateSerial } from '../core/date.js';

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
  /** Of the whole workbook. A cell takes the number of its picture from it. */
  pictures: CellImages;
  /** Workbook parts that the cells need. Shared, so that copies of a context report too. */
  uses: { dynamicArrays?: boolean; filterRange?: string; headerPictures?: PlacedPicture[] };
}

// Readers take an error code as it stands, without the _x escapes of strings.
function errorXml(code: string): string {
  return code
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('\r', '&#13;');
}

// ExcelJS also takes Sheet!A1 without a hash as a place in the workbook. The
// sheet part excludes what no sheet name holds, so URLs and paths stay external.
const bareLocation = /^(?:'[^*?:/\\[\]]+'|[^'!#*?:/\\[\]]+)![a-zA-Z]+\d+$/;

function cellXml(
  { address, valueSnapshot: value, heldStyle, note }: Cell,
  context: ExportContext,
  groups: ReadonlyMap<string, FormulaGroup>,
): string {
  const { strings, styles, date1904, links, relationships } = context;
  let formula = '';
  let metadata = '';
  let linked = false;
  if (value instanceof JsonValue) value = value.text;
  if (value && typeof value === 'object' && !(value instanceof Date)) {
    if ('hyperlink' in value) {
      linked = true;
      const tip = value.tooltip === undefined ? '' : ` tooltip="${escapeAttribute(value.tooltip)}"`;
      // A place in this workbook is a location without a relationship, as Excel writes it.
      // A lone or doubled hash would not read back from a location.
      const location = /^#[^#]/.test(value.hyperlink)
        ? value.hyperlink.slice(1)
        : bareLocation.test(value.hyperlink)
          ? value.hyperlink
          : undefined;
      if (location !== undefined)
        links.push(`<hyperlink ref="${address}" location="${escapeAttribute(location)}"${tip}/>`);
      else {
        const id = `rId${relationships.length + 1}`;
        links.push(`<hyperlink ref="${address}" r:id="${id}"${tip}/>`);
        // Relationship targets are URIs, not OOXML strings.
        const target = value.hyperlink
          .replaceAll('&', '&amp;')
          .replaceAll('"', '&quot;')
          .replaceAll('<', '&lt;')
          .replaceAll('>', '&gt;')
          // Attribute normalization would turn these into spaces.
          .replaceAll('\t', '&#9;')
          .replaceAll('\n', '&#10;')
          .replaceAll('\r', '&#13;');
        relationships.push(
          `<Relationship Id="${id}" Type="${officeRels}/hyperlink" Target="${target}" TargetMode="External"/>`,
        );
      }
    }
    if ('formula' in value || 'sharedFormula' in value) {
      formula = formulaXml(address, value, groups);
      if ('dynamic' in value && value.dynamic) {
        metadata = ' cm="1"';
        context.uses.dynamicArrays = true;
      }
      value = value.result ?? null;
    } else if ('hyperlink' in value) value = value.text;
  }
  const isText =
    !formula &&
    (value === null ||
      typeof value === 'string' ||
      (typeof value === 'object' && ('richText' in value || 'sharedString' in value)));
  const index = styles.indexOf(styles.capture(heldStyle), value instanceof Date, isText, linked);
  const attrs = `r="${address}"` + (index ? ` s="${index}"` : '') + metadata;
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
  if (typeof value === 'object' && 'error' in value) {
    const picture = value.image ? ` vm="${context.pictures.index(value.image)}"` : '';
    return `<c ${attrs} t="e"${picture}>${formula}<v>${errorXml(value.error)}</v></c>`;
  }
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

// A streamed sheet opens before its dimension is known. ExcelJS omits it there too.
export function worksheetPreamble(
  sheet: Worksheet,
  fitToPage: boolean,
  filterMode?: boolean,
  dimension?: string,
) {
  // Readers that do not know the descent of a font may skip it.
  const xml = [
    declaration,
    `<worksheet xmlns="${spreadsheet}" xmlns:r="${officeRels}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac" mc:Ignorable="x14ac">`,
  ];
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
  // Excel ignores a default other than 15 unless it is marked as custom.
  const custom = props.defaultRowHeight === 15 ? '' : ' customHeight="1"';
  xml.push(
    `<sheetFormatPr defaultRowHeight="${props.defaultRowHeight}"${custom}${widthAttr} outlineLevelCol="${props.outlineLevelCol}" outlineLevelRow="${props.outlineLevelRow}" x14ac:dyDescent="${props.dyDescent}"/>`,
  );
  return xml.join('');
}

// A streaming worksheet records column styles in the same registry as its rows.
// Even an empty column list is final once the first row has been flushed.
export function columnsXml(sheet: Worksheet, styles: Styles): string {
  const { defaultColWidth } = sheet.propertiesForExport;
  const columns: string[] = [];
  for (const column of sheet.storedColumns()) {
    const number = column.number;
    const width = column.storedWidth(defaultColWidth);
    const style = styles.indexOf(column.styleSnapshot, false);
    const axis = axisAttrs(column);
    if (!axis && !style && width === undefined) continue;
    // openpyxl and LibreOffice do not apply the default of the sheet to a
    // record without a width. Excel repeats it without the custom flag.
    const size = width === undefined ? `"${defaultColWidth}"` : `"${width}" customWidth="1"`;
    const attrs = `${axis} width=${size}` + (style ? ` style="${style}"` : '');
    columns.push(`<col min="${number}" max="${number}"${attrs}/>`);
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
    const index = context.styles.followerIndex(cell.master, cell.heldStyle);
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

interface ProjectedRow {
  number: number;
  row: Row | undefined;
  implicit: ReadonlyMap<number, number> | undefined;
  preserveBlank: 'marker' | 'stored' | false;
}

export function rowXml(
  { number, row, implicit, preserveBlank }: ProjectedRow,
  context: ExportContext,
  groups: ReadonlyMap<string, FormulaGroup>,
): string {
  const allocated = row?.allocatedCells() ?? [];
  const cells = cellsXml(number, allocated, implicit, context, groups);
  if (!row) return cells ? `<row r="${number}">${cells}</row>` : `<row r="${number}"/>`;
  const height = row.height === undefined ? '' : ` ht="${row.height}" customHeight="1"`;
  const style = context.styles.indexOf(row.styleSnapshot, false);
  const attrs = height + axisAttrs(row) + (style ? ` s="${style}" customFormat="1"` : '');
  if (cells || attrs) return `<row r="${row.number}"${attrs}>${cells}</row>`;
  // Document output retains the row of a blank handle without writing
  // a cell. A bare row handle alone does not survive a second export.
  return preserveBlank === 'marker' || (preserveBlank === 'stored' && allocated.length)
    ? `<row r="${row.number}"/>`
    : '';
}

export function captureSheetSettings(
  sheet: Worksheet,
  context: ExportContext,
  initialFit?: boolean,
) {
  const setup = exportedPageSetup(sheet.pageSetup, initialFit);
  const background = sheet.backgroundForExport();
  const filter = captureFilter(sheet);
  if (filter.filterRange !== undefined) context.uses.filterRange = filter.filterRange;
  // Read once, for the texts and the pictures.
  const header = captureHeaderFooter(sheet.headerFooter);
  const pictures = headerPictures(header, sheet);
  if (pictures.length) context.uses.headerPictures = pictures;
  return {
    background,
    ...filter,
    validationsXml: validationsXml(sheet.dataValidations, context.date1904),
    rowBreaksXml: breaksXml(sheet.rowBreaks),
    ignoredErrorsXml: ignoredErrorsXml(sheet.ignoredErrors),
    fitToPage: setup.page.fitToPage,
    pageXml: pageXml(setup),
    headerFooterXml: headerFooterXml(header),
    conditionalFormattings: sheet.commitConditionalFormatting(),
  };
}

/** Everything after the protection, whose password can still be hashing. */
export function worksheetEnd(
  sheet: Worksheet,
  context: ExportContext,
  captured: ReturnType<typeof captureSheetSettings>,
  merges = sheet.mergedRanges,
): string {
  const xml = [captured.filterXml];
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
    captured.ignoredErrorsXml,
    context.drawingId ? `<drawing r:id="${context.drawingId}"/>` : '',
    context.legacyId ? `<legacyDrawing r:id="${context.legacyId}"/>` : '',
    context.uses.headerPictures ? `<legacyDrawingHF r:id="${headerRelationship}"/>` : '',
    context.backgroundId ? `<picture r:id="${context.backgroundId}"/>` : '',
    context.tableIds.length
      ? `<tableParts count="${context.tableIds.length}">${context.tableIds.map((id) => `<tablePart r:id="${id}"/>`).join('')}</tableParts>`
      : '',
    conditional.extensions,
    '</worksheet>',
  );
  return xml.join('');
}

// Visit the union of stored rows and style projections in order. Committing
// a writer prefix must neither read later styles nor reopen earlier rows.
export function* projectedRows(
  sheet: Worksheet,
  rows: readonly Row[],
  styles: Styles,
  document: boolean,
  through = sheet.rowCount,
): Generator<ProjectedRow> {
  const first = sheet.firstPendingRow;
  const projection =
    sheet.hasImplicitCells && (styles.useStyles || document)
      ? implicitStyles(sheet, styles, first, through, document)
      : undefined;
  let index = 0;
  function stored(row: Row, marker = false): ProjectedRow {
    return {
      number: row.number,
      row,
      implicit: projection?.cells(row.number, row),
      preserveBlank: document && (marker ? 'marker' : 'stored'),
    };
  }
  if (projection)
    for (const { start, end } of projection.spans) {
      const last = Math.min(end, through);
      for (let number = Math.max(start, first); number <= last; number++) {
        while (index < rows.length && rows[index]!.number < number) yield stored(rows[index++]!);
        if (rows[index]?.number === number) yield stored(rows[index++]!, true);
        else {
          const implicit = projection.cells(number, undefined);
          if (document || implicit)
            yield { number, row: undefined, implicit, preserveBlank: document && 'marker' };
        }
      }
    }
  while (index < rows.length && rows[index]!.number <= through) yield stored(rows[index++]!);
}

// Batch short markers so a full-height range does not retain a million strings.
function* documentRows(
  sheet: Worksheet,
  rows: readonly Row[],
  context: ExportContext,
  groups: ReadonlyMap<string, FormulaGroup>,
) {
  const batch: string[] = [];
  for (const item of projectedRows(sheet, rows, context.styles, true)) {
    batch.push(rowXml(item, context, groups));
    if (batch.length >= 4096) {
      yield batch.join('');
      batch.length = 0;
    }
  }
  if (batch.length) yield batch.join('');
}

export function worksheetXml(sheet: Worksheet, context: ExportContext): string {
  const rows = sheet.allocatedRows();
  const { groups, merges } = documentGroups(sheet, rows);
  const captured = captureSheetSettings(sheet, context);
  return [
    worksheetPreamble(
      sheet,
      captured.fitToPage,
      captured.filterMode,
      storedDimension(sheet, merges),
    ),
    columnsXml(sheet, context.styles),
    '<sheetData>',
    ...documentRows(sheet, rows, context, groups),
    '</sheetData>',
    protectionXml(sheet.sheetProtection),
    // Only the streaming writer emits a merge tag for a one-cell merge.
    worksheetEnd(
      sheet,
      context,
      captured,
      merges.filter((range) => range.count > 1),
    ),
  ].join('');
}
