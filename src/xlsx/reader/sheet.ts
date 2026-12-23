import { tableBounds, tableFromGrid } from '../../core/table-import.js';
import { readSortState } from '../sort.js';
import { StyleEditor } from '../../core/field-editor.js';
import type { Cell } from '../../core/cell.js';
import { internalLink } from '../../core/hyperlink.js';
import { isHyperlinkLabel } from '../../core/value.js';
import { readDrawing, imageRef } from '../drawing.js';
import { readNotes } from '../notes.js';
import { restoreFilterCriteria } from '../../core/filter.js';
import { readFilterColumn } from '../filter.js';
import { readTable } from '../table.js';
import { readProtection } from '../protection.js';
import { x14 } from '../visual-rules.js';
import type { conditionalReader } from '../conditional-formatting.js';
import { readColor } from '../color.js';
import { Range } from '../../core/range.js';
import { readValidations } from '../validation.js';
import { readPage, readBreaks } from '../page-setup.js';
import { readSheetViews } from '../sheet-views.js';
import { readHeaderFooter } from '../header-footer.js';
import { sheetProperties } from '../../core/properties.js';
import type { Axis } from '../../core/axis.js';
import { checkColumn, parseAddress } from '../../core/address.js';
import type { CellStyle } from '../../core/style.js';
import type { Worksheet } from '../../core/worksheet.js';
import { spreadsheet } from '../xml.js';
import { type Budget, invalid } from './budget.js';
import { readFlag, child, children, type XmlNode } from './node.js';
import { single, type Package } from './package.js';
import { isDateFormat } from './styles.js';
import { type SharedString, decodeText, readValue } from './values.js';

interface RowContext {
  styles: readonly (CellStyle | StyleEditor)[];
  date1904: boolean;
  budget: Budget;
  strings: readonly SharedString[];
  ignoreStyles?: boolean;
  inheritRowStyle?: boolean;
  indexes?: boolean;
  sharedMaster?: (address: string, master: { formula: string; row: number; col: number }) => void;
}
interface Context extends RowContext {
  differentials: readonly CellStyle[];
  tableNames: Set<string>;
  tableIds: Set<number>;
  imageIds: ReadonlyMap<string, number>;
  readConditionals: ReturnType<typeof conditionalReader>;
}

export function index(s: string | undefined): number {
  if (s === undefined || !/^\d+$/.test(s) || !Number.isSafeInteger(Number(s))) invalid();
  return Number(s);
}

function applyFormat(target: Cell | Axis, context: RowContext, id: number) {
  if (!id) return;
  const style = context.styles[id] ?? invalid();
  if (style instanceof StyleEditor) target.attachStyle(style);
  else target.style = style;
}

function readAxis(
  target: Axis,
  attrs: XmlNode['attrs'],
  context: RowContext,
  styleIndex: string | undefined,
): void {
  if (attrs.hidden !== undefined) target.hidden = readFlag(attrs.hidden);
  if (attrs.outlineLevel !== undefined) target.outlineLevel = index(attrs.outlineLevel);
  if (!context.ignoreStyles && styleIndex !== undefined) {
    applyFormat(target, context, index(styleIndex));
  }
}

function readProperties(root: XmlNode, sheet: Worksheet): void {
  const format = child(root, 'sheetFormatPr')?.attrs;
  const properties = sheet.properties;
  if (format) {
    for (const key of [
      'outlineLevelRow',
      'outlineLevelCol',
      'defaultColWidth',
      'defaultRowHeight',
    ] as const) {
      if (format[key] !== undefined) properties[key] = Number(format[key]);
    }
    // ExcelJS defaults an omitted descent to zero only inside an imported format.
    properties.dyDescent = Number(format['x14ac:dyDescent'] ?? 0);
  }
  const pr = child(root, 'sheetPr');
  if (pr) {
    const tabColor = readColor(child(pr, 'tabColor'));
    if (tabColor) properties.tabColor = { ...tabColor };
    const outline = child(pr, 'outlinePr')?.attrs;
    if (outline)
      properties.outlineProperties = {
        summaryBelow: readFlag(outline.summaryBelow ?? '1'),
        summaryRight: readFlag(outline.summaryRight ?? '1'),
      };
  }
  sheetProperties(properties);
}

function readColumns(node: XmlNode, sheet: Worksheet | undefined, context: RowContext): void {
  let last = 0;
  for (const { attrs } of children(node, 'col')) {
    const min = index(attrs.min),
      max = index(attrs.max);
    checkColumn(max);
    if (min <= last || max < min) invalid();
    context.budget.take('maxColumns', max - last);
    last = max;
    if (!sheet) continue;
    for (let i = min; i <= max; i++) {
      const column = sheet.getColumn(i);
      if (attrs.width !== undefined) column.width = Number(attrs.width);
      readAxis(column, attrs, context, attrs.style);
    }
  }
}

export function rowDecoder(sheet: Worksheet, context: RowContext) {
  const { strings, date1904 } = context;
  const shared = new Map<number, Range>();
  let previous = 0;
  let hasColumns = false;
  return {
    columns(node: XmlNode, apply = true) {
      if (previous || hasColumns) invalid();
      hasColumns = true;
      readColumns(node, apply ? sheet : undefined, context);
    },
    row(node: XmlNode) {
      const n = node.attrs.r === undefined ? previous + 1 : index(node.attrs.r);
      if (n <= previous) invalid();
      previous = n;
      const row = sheet.getRow(n);
      readAxis(row, node.attrs, context, node.attrs.s);
      if (node.attrs.ht !== undefined) row.height = Number(node.attrs.ht);
      let col = 0;
      for (const c of node.children) {
        if (c.name !== 'c' || c.uri !== spreadsheet) invalid('UNSUPPORTED');
        if (c.attrs.r !== undefined) {
          const ref = parseAddress(c.attrs.r);
          if (ref.row !== n || ref.col <= col) invalid();
          col = ref.col;
        } else col++;
        const id = context.ignoreStyles ? 0 : index(c.attrs.s ?? '0');
        // Empty placeholders, including blank merge followers, inherit on document lookup.
        const blank = !id && !c.children.length && !context.inheritRowStyle;
        const cell = blank ? row.getCell(col) : row.importCell(col);
        // ExcelJS streaming readers apply row defaults but never column defaults.
        if (!id && context.inheritRowStyle) cell.inheritStyle(row, undefined);
        else applyFormat(cell, context, id);
        if (context.indexes && c.attrs.t === 's') {
          const value = child(c, 'v');
          if (c.children.length !== 1 || !value || value.children.length || c.text.trim())
            invalid();
          cell.value = { sharedString: index(value.text) };
        } else {
          const value = readValue(
            c,
            strings,
            date1904,
            // A row format alone does not turn a numeric formula cache into a date.
            isDateFormat(cell.numFmt) && (id !== 0 || !child(c, 'f')),
            cell.address,
            shared,
          );
          cell.value = value;
          if (
            context.sharedMaster &&
            value &&
            typeof value === 'object' &&
            'shareType' in value &&
            value.shareType === 'shared'
          )
            context.sharedMaster(cell.address, { formula: value.formula, row: n, col });
        }
      }

      return row;
    },
  };
}

const sections = new Set([
  'sheetPr',
  'sheetProtection',
  'tableParts',
  'legacyDrawing',
  'drawing',
  'picture',
  'dimension',
  'sheetViews',
  'sheetFormatPr',
  'cols',
  'sheetData',
  'autoFilter',
  'headerFooter',
  'dataValidations',
  'mergeCells',
  'hyperlinks',
  'pageMargins',
  'pageSetup',
  'rowBreaks',
  'printOptions',
  'extLst',
]);
export function readSheet(pkg: Package, path: string, sheet: Worksheet, context: Context): void {
  const { date1904, budget } = context;
  const decoder = rowDecoder(sheet, context);
  const rels = pkg.relationships(path, [
    'hyperlink',
    'table',
    'comments',
    'vmlDrawing',
    'drawing',
    'image',
  ]);
  const skipData = budget.ignores('sheetData');
  const root = pkg.read(path, 'worksheet', (node, parent, section) => {
    if (
      node.name === 'cfRule' &&
      parent?.name === 'conditionalFormatting' &&
      node.uri === parent.uri &&
      (node.uri === spreadsheet || node.uri === x14)
    )
      budget.take('maxConditionalRules');
    if (node.uri === spreadsheet && parent.uri === spreadsheet) {
      if (node.name === 'c' && parent.name === 'row') budget.take('maxCells');
      if (node.name === 'row' && parent.name === 'sheetData') budget.take('maxRows');
    }
    if (section.uri === spreadsheet && budget.ignores(section.name)) {
      // Keep the required sheetData shell and check linked drawing references below.
      if (section.name === 'sheetData') return node !== section;
      if (
        section.name === 'conditionalFormatting' ||
        (sections.has(section.name) &&
          section.name !== 'drawing' &&
          section.name !== 'legacyDrawing')
      )
        return true;
    }
    if (node.uri !== spreadsheet || parent.uri !== spreadsheet) return false;
    if (node.name === 'extLst' && parent.name === 'cfRule' && budget.ignores('extLst')) return true;
    if (node.name === 'cols' && parent.name === 'worksheet') {
      decoder.columns(node);
    }
    if (node.name !== 'row' || parent.name !== 'sheetData') return false;
    decoder.row(node);
    return true;
  });
  const seen = new Set<string>();
  for (const section of root.children) {
    if (section.uri === spreadsheet && section.name === 'conditionalFormatting') continue;
    if (section.uri !== spreadsheet || !sections.has(section.name)) invalid('UNSUPPORTED');
    if (seen.has(section.name)) invalid();
    seen.add(section.name);
  }
  for (const group of context.readConditionals(root, budget))
    sheet.conditionalFormattings.push(group);
  const data = child(root, 'sheetData');
  if (!data || data.children.length) invalid();
  readProperties(root, sheet);
  const protection = child(root, 'sheetProtection');
  if (protection) sheet.loadProtection(readProtection(protection));
  sheet.pageSetup = readPage(root);
  const breaks = child(root, 'rowBreaks');
  if (breaks) for (const brk of readBreaks(breaks)) sheet.rowBreaks.push(brk);
  const views = child(root, 'sheetViews');
  if (views) {
    sheet.views = readSheetViews(views);
    const grid = sheet.views[0]?.showGridLines;
    if (grid !== undefined) sheet.properties.showGridLines = grid;
  }
  const filter = child(root, 'autoFilter');
  if (filter) {
    sheet.autoFilter = filter.attrs.ref ?? invalid();
    const mode = child(root, 'sheetPr')?.attrs.filterMode;
    const sort = child(filter, 'sortState');
    if (sort && filter.children.at(-1) !== sort) invalid();
    const fields = sort ? filter.children.slice(0, -1) : filter.children;
    if (filter.children.length || mode !== undefined)
      restoreFilterCriteria(sheet, {
        ...(mode !== undefined && { filterMode: readFlag(mode) }),
        ref: sheet.autoFilter,
        ...(sort && { sortState: readSortState(sort) }),
        columns: fields.map((node) => readFilterColumn(node, filter.uri)),
      });
  }
  const validation = child(root, 'dataValidations');
  if (validation) readValidations(validation, sheet.dataValidations, date1904, budget);
  const header = child(root, 'headerFooter');
  sheet.headerFooter = header ? readHeaderFooter(header) : {};
  const links = child(root, 'hyperlinks');
  if (links && !skipData)
    for (const { attrs } of children(links, 'hyperlink')) {
      const ref = attrs.ref ?? invalid();
      const id = attrs['r:id'];
      const rel = id === undefined ? undefined : rels.get(id);
      if (id !== undefined && rel?.kind !== 'hyperlink') invalid('PACKAGE');
      const location =
        attrs.location === undefined ? undefined : internalLink(decodeText(attrs.location));
      if (location && rel && location !== rel.target) invalid('UNSUPPORTED');
      const hyperlink = rel?.target ?? location ?? invalid('PACKAGE');
      const { row, col } = parseAddress(ref);
      // Only a cell already counted by the row decoder can carry a link.
      // A relationship alone must never materialize another row or cell.
      const cell = sheet.findCell(row, col) ?? invalid('UNSUPPORTED');
      const text = cell.value ?? '';
      if (!isHyperlinkLabel(text)) invalid('UNSUPPORTED');
      cell.value = {
        text,
        hyperlink,
        ...(attrs.tooltip !== undefined && { tooltip: decodeText(attrs.tooltip) }),
      };
    }
  const merges = child(root, 'mergeCells');
  if (merges)
    for (const merge of children(merges, 'mergeCell')) {
      budget.take('maxMerges');
      budget.checkpoint();
      sheet.mergeCellsWithoutStyle(Range.parseCorners(merge.attrs.ref ?? invalid()));
    }

  const picture = child(root, 'picture'),
    drawingRef = child(root, 'drawing');
  const background = picture ? imageRef(rels, context.imageIds, picture.attrs['r:id']) : undefined;
  const drawingPath = single(rels, 'drawing');
  if (drawingRef || drawingPath) {
    if (
      !drawingRef ||
      !drawingPath ||
      rels.get(drawingRef.attrs['r:id'] ?? invalid())?.kind !== 'drawing'
    )
      invalid('PACKAGE');
    const drawingRoot = pkg.drawing(drawingPath);
    const drawingRels = pkg.relationships(drawingPath, ['image', 'hyperlink']);
    sheet.loadImages(
      budget.ignores('drawing')
        ? []
        : readDrawing(sheet, drawingRoot, drawingRels, context.imageIds),
      background,
    );
  } else if (background !== undefined) sheet.loadImages([], background);
  const comments = single(rels, 'comments');
  const legacy = child(root, 'legacyDrawing');
  const drawing = single(rels, 'vmlDrawing');
  if (legacy || drawing) {
    if (
      !drawing ||
      !legacy ||
      !comments ||
      rels.get(legacy.attrs['r:id'] ?? invalid())?.kind !== 'vmlDrawing'
    )
      invalid('UNSUPPORTED');
  }
  if (comments) {
    const records = pkg.read(comments, 'comments', (node) => {
      if (node.name === 'comment') budget.take('maxNotes');
      return false;
    });
    const shapes = drawing ? pkg.noteDrawing(drawing) : undefined;
    if (!skipData) readNotes(sheet, records, shapes);
  }
  const parts = child(root, 'tableParts');
  if (parts) {
    const entries = children(parts, 'tablePart');
    if (
      entries.length !== parts.children.length ||
      (parts.attrs.count !== undefined && index(parts.attrs.count) !== entries.length)
    )
      invalid();
    for (const item of entries) {
      budget.take('maxTables');
      const rel = rels.get(item.attrs['r:id'] ?? invalid());
      if (!rel || rel.kind !== 'table') invalid('PACKAGE');
      const part = pkg.read(rel.target, 'table');
      const id = index(part.attrs.id);
      if (!id || context.tableIds.has(id)) invalid();
      context.tableIds.add(id);
      const metadata = readTable(part, budget, context.differentials);
      const range = tableBounds(metadata);
      for (const key of new Set([
        metadata.name.toLowerCase(),
        metadata.displayName.toLowerCase(),
      ])) {
        if (context.tableNames.has(key)) invalid();
        context.tableNames.add(key);
      }
      sheet.importTable(tableFromGrid(sheet, metadata, range, () => budget.checkpoint()));
    }
  }
}
