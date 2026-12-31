import { tableBounds, tableFromGrid } from '../../core/table-import.js';
import { readSortState } from '../sort.js';
import { copySortState } from '../../core/sort.js';
import { StyleEditor } from '../../core/field-editor.js';
import type { Cell } from '../../core/cell.js';
import { Row } from '../../core/row.js';
import { ValueType } from '../../core/enums.js';
import { isFormulaFollower, isHyperlinkLabel, type CellImage } from '../../core/value.js';
import { CoveredGroups, ungroupedFormula } from '../../core/formula-groups.js';
import { readDrawings } from './kept-drawings.js';
import type { KeptParts } from './kept-parts.js';
import { readNotes } from '../notes.js';
import { readHeaderPictures } from '../header-pictures.js';
import { filterRange, restoreFilterCriteria } from '../../core/filter.js';
import { readFilterColumns } from '../filter.js';
import { readTable } from '../table.js';
import { readIgnoredErrors } from '../ignored-errors.js';
import { readProtection } from '../protection.js';
import { x14 } from '../visual-rules.js';
import type { conditionalReader } from '../conditional-formatting.js';
import { readColor } from '../color.js';
import { Range } from '../../core/range.js';
import { readValidations, extendedValidations } from '../validation.js';
import { readPage, readBreaks } from '../page-setup.js';
import { readSheetViews } from '../sheet-views.js';
import { readHeaderFooter } from '../header-footer.js';
import { sheetProperties, type WorksheetProperties } from '../../core/properties.js';
import type { Axis } from '../../core/axis.js';
import { MAX_COLUMNS, parseAddress, MAX_ROWS } from '../../core/address.js';
import type { CellStyle } from '../../core/style.js';
import type { Worksheet } from '../../core/worksheet.js';
import { spreadsheet } from '../xml.js';
import { type Budget, invalid, optional } from './budget.js';
import { child, children, type XmlNode } from './node.js';
import { first, type Package, type Relationships } from './package.js';
import { isDateStyle } from './styles.js';
import {
  type SharedMaster,
  type SharedString,
  decodeText,
  ownFormula,
  readValue,
  sharedFormulas,
} from './values.js';

interface RowContext {
  styles: readonly (CellStyle | StyleEditor)[];
  date1904: boolean;
  budget: Budget;
  strings: readonly SharedString[];
  ignoreStyles?: boolean;
  inheritRowStyle?: boolean;
  /** Leave unstyled blank cells unallocated, as ExcelJS document loads do. */
  skipBlanks?: boolean;
  indexes?: boolean;
  /** Earlier rows stay available, so a shared formula can still widen its range. */
  keepsRows?: boolean;
  /** The cm values of dynamic array formulas. */
  dynamicCells?: ReadonlySet<number> | undefined;
  /** The pictures in cells, by vm number. */
  cellImages?: ReadonlyMap<number, CellImage> | undefined;
  /** Refuse records that the model would lose, for rows on their way to a file. */
  strict?: boolean;
  /** Collects the masters of shared formulas by address, for links to released rows. */
  masters?: Map<string, SharedMaster>;
}
interface Context extends RowContext {
  differentials: readonly CellStyle[];
  tableNames: Set<string>;
  imageIds: ReadonlyMap<string, number>;
  keptParts: KeptParts;
  readConditionals: ReturnType<typeof conditionalReader>;
}

export function index(s: string | undefined): number {
  if (s === undefined || !/^\d+$/.test(s) || !Number.isSafeInteger(Number(s))) invalid();
  return Number(s);
}

function applyFormat(target: Cell | Axis, context: RowContext, id: number) {
  if (!id) return;
  const style = context.styles[id];
  // ExcelJS reads a cell without its record as unstyled. It fails without any
  // records, which would also turn every date into a number.
  if (!style) return context.strict || !context.styles.length ? invalid() : undefined;
  // ExcelJS gives each row its own copy. Cells and columns share theirs.
  if (target instanceof Row && style instanceof StyleEditor) target.attachStyle(style.snapshot);
  else if (style instanceof StyleEditor) target.attachStyle(style);
  else target.style = style;
}

function readAxis(
  target: Axis,
  attrs: XmlNode['attrs'],
  context: RowContext,
  styleIndex: string | undefined,
): void {
  if (attrs.hidden !== undefined) target.hidden = attrs.hidden === '1' || attrs.hidden === 'true';
  optional(() => (target.outlineLevel = Number(attrs.outlineLevel ?? 0)));
  if (!context.ignoreStyles && styleIndex !== undefined) {
    applyFormat(target, context, index(styleIndex));
  }
}

// Other writers exceed the 255 characters that Excel allows.
const columnWidth = (text: string | undefined) => Math.min(Number(text), 255);

function readProperties(root: XmlNode, sheet: Worksheet): void {
  const { properties } = sheet;
  // One unsupported setting must not affect the others.
  const assign = (setting: Partial<WorksheetProperties>) =>
    optional(() => {
      sheetProperties(setting);
      Object.assign(properties, setting);
    });
  const format = child(root, 'sheetFormatPr')?.attrs;
  if (format) {
    for (const key of [
      'outlineLevelRow',
      'outlineLevelCol',
      'defaultColWidth',
      'defaultRowHeight',
    ] as const) {
      const value = key === 'defaultColWidth' ? columnWidth(format[key]) : Number(format[key]);
      // A zero size in a file is damage. Only the outline levels may be zero.
      if (format[key] !== undefined && (value || key.startsWith('outline')))
        assign({ [key]: value });
    }
    // ExcelJS defaults an omitted descent to zero only inside an imported format.
    properties.dyDescent = 0;
    assign({ dyDescent: Number(format['x14ac:dyDescent'] ?? 0) });
  }
  const pr = child(root, 'sheetPr');
  if (pr) {
    const tabColor = readColor(child(pr, 'tabColor'));
    if (tabColor) properties.tabColor = { ...tabColor };
    const outline = child(pr, 'outlinePr')?.attrs;
    if (outline)
      properties.outlineProperties = {
        summaryBelow: outline.summaryBelow !== '0' && outline.summaryBelow !== 'false',
        summaryRight: outline.summaryRight !== '0' && outline.summaryRight !== 'false',
      };
  }
}

function readColumns(node: XmlNode, sheet: Worksheet | undefined, context: RowContext): void {
  const ranges = children(node, 'col')
    .map(({ attrs }) => ({ attrs, min: index(attrs.min), max: index(attrs.max) }))
    .sort((a, b) => a.min - b.min);
  let last = 0;
  for (const range of ranges) {
    // The first of two overlapping records owns the columns, as in ExcelJS.
    const min = Math.max(range.min, last + 1),
      max = Math.min(range.max, MAX_COLUMNS);
    if (max < min) continue;
    context.budget.take('maxColumns', max - last);
    last = max;
    if (!sheet) continue;
    const { attrs } = range;
    for (let i = min; i <= max; i++) {
      const column = sheet.getColumn(i);
      if (attrs.width !== undefined) optional(() => (column.width = columnWidth(attrs.width)));
      readAxis(column, attrs, context, attrs.style);
    }
  }
}

export function rowDecoder(sheet: Worksheet, context: RowContext) {
  const { strings, date1904, masters = new Map<string, SharedMaster>() } = context;
  const shared = sharedFormulas(
    context.budget,
    masters,
    context.keepsRows
      ? ({ top, left, bottom, right }) => sheet.getCell(top, left).extendSharedRange(bottom, right)
      : undefined,
  );
  let previous = 0,
    last = 0;
  let hasColumns = false;
  let lostMaster = false;
  // Skipped blanks by grid position, so that a link can still select one.
  const blanks = new Set<number>();
  const position = (row: number, col: number) => (row - 1) * MAX_COLUMNS + col;
  // The records of a file need no order, and ExcelJS keeps the last one for a
  // position. A reader that releases its rows returns every record instead.
  function replace(cell: Cell) {
    const master = masters.get(cell.address);
    if (master) lostMaster = master.replaced = true;
  }
  function openRow(n: number): Row {
    previous = n;
    if (n > last) {
      last = n;
      return sheet.getRow(n);
    }
    if (context.strict) invalid();
    if (context.keepsRows && masters.size)
      for (const cell of sheet.findRow(n)?.storedCells() ?? []) replace(cell);
    return sheet.replaceRow(n);
  }
  return {
    get hasGroups(): boolean {
      return masters.size > 0;
    },
    linkedCell(row: number, col: number): Cell | undefined {
      const cell = sheet.findCell(row, col);
      return cell ?? (blanks.has(position(row, col)) ? sheet.getCell(row, col) : undefined);
    },
    columns(node: XmlNode, apply = true) {
      // The last of several lists replaces the others, as in ExcelJS.
      if (hasColumns && apply) sheet.loadColumns([]);
      hasColumns = true;
      readColumns(node, apply ? sheet : undefined, context);
    },
    /** Followers get their own expression if a later record replaced their master. */
    finish() {
      if (!lostMaster) return;
      for (const cell of sheet.cellsWithin(new Range(1, 1, MAX_ROWS, MAX_COLUMNS))) {
        const value = cell.storedFormula;
        const master = value && isFormulaFollower(value) && masters.get(value.sharedFormula);
        if (!master || !master.replaced) continue;
        context.budget.checkpoint();
        cell.value = ungroupedFormula(value, ownFormula(master, cell, context.budget));
      }
    },
    row(node: XmlNode) {
      const n = node.attrs.r === undefined ? previous + 1 : index(node.attrs.r);
      const row = openRow(n);
      readAxis(row, node.attrs, context, node.attrs.s);
      if (node.attrs.ht !== undefined) optional(() => (row.height = Number(node.attrs.ht)));
      let col = 0,
        lastCol = 0;
      const rowText = String(n);
      for (const c of node.children) {
        if (c.name !== 'c' || c.uri !== spreadsheet) continue;
        if (c.attrs.r !== undefined) {
          const code = c.attrs.r.charCodeAt(0);
          if (
            code >= 65 &&
            code <= 90 &&
            c.attrs.r.length === rowText.length + 1 &&
            c.attrs.r.endsWith(rowText)
          ) {
            col = code - 64;
          } else {
            const ref = parseAddress(c.attrs.r);
            if (ref.row !== n) invalid();
            col = ref.col;
          }
        } else col++;
        const id = context.ignoreStyles || c.attrs.s === undefined ? 0 : index(c.attrs.s);
        if (col > lastCol) lastCol = col;
        else {
          if (context.strict) invalid();
          const cell = row.storedCell(col);
          // An unstyled blank says nothing about the cell. ExcelJS skips it too.
          if (cell && !id && !c.children.length) continue;
          if (cell) {
            replace(cell);
            row.dropCell(cell);
          }
        }
        // Empty placeholders, including blank merge followers, inherit on document lookup.
        const blank = !id && !c.children.length && !context.inheritRowStyle;
        if (blank && context.skipBlanks) {
          blanks.add(position(n, col));
          continue;
        }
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
            isDateStyle(cell.styleSnapshot) && (id !== 0 || !child(c, 'f')),
            { row: n, col },
            shared,
            context.strict,
          );
          if (
            value &&
            typeof value === 'object' &&
            'shareType' in value &&
            value.shareType === 'array' &&
            context.dynamicCells?.has(Number(c.attrs.cm))
          )
            value.dynamic = true;
          const image = context.cellImages?.get(Number(c.attrs.vm));
          // The workbook gets its images after the sheets, so skip its check.
          const failed =
            value && typeof value === 'object' && 'error' in value && value.error === '#VALUE!';
          if (image && failed) cell.loadValue({ error: '#VALUE!', image });
          else cell.value = value;
        }
      }

      return row;
    },
  };
}

// The form of a cell or range. Its coordinates can still lie outside the grid.
const cellRange = /^\$?[a-z]+\$?\d+(?::\$?[a-z]+\$?\d+)?$/i;

// ExcelJS skips all other worksheet sections too.
const sections = new Set([
  'sheetPr',
  'sheetProtection',
  'tableParts',
  'legacyDrawing',
  'legacyDrawingHF',
  'drawing',
  'picture',
  'sheetViews',
  'sheetFormatPr',
  'cols',
  'sheetData',
  'autoFilter',
  'headerFooter',
  'dataValidations',
  'conditionalFormatting',
  'mergeCells',
  'hyperlinks',
  'pageMargins',
  'pageSetup',
  'rowBreaks',
  'ignoredErrors',
  'printOptions',
  'extLst',
]);

// A section can point to a part that is missing or has another purpose.
function linkedPart(rels: Relationships, node: Pick<XmlNode, 'attrs'> | undefined, kind: string) {
  const rel = rels.get(node?.attrs['r:id'] ?? '');
  return rel?.kind === kind ? rel.target : undefined;
}

// An internal location reads like the target of a link, with a leading hash.
// Beside an external target it is the fragment of that address.
function linkTarget(rels: Relationships, node: XmlNode): string {
  const target = linkedPart(rels, node, 'hyperlink');
  const location = decodeText(node.attrs.location ?? '');
  const fragment = location.startsWith('#') ? location : '#' + location;
  if (target === undefined) return location ? fragment : invalid();
  return location && !target.includes('#') ? target + fragment : target;
}

// Links reach every cell of a small range. A larger one, such as a whole
// column, reaches only the cells that the sheet already has.
const filledLinkArea = 1000;

// The existing cells by row and by column, so that each large link can walk the
// shorter side of its range instead of every row of the sheet.
type Line = [number, Cell[]];
function lines(cells: readonly Cell[], key: 'row' | 'col', order: 'row' | 'col'): Line[] {
  const groups = new Map<number, Cell[]>();
  for (const cell of cells) {
    const group = groups.get(cell[key]);
    if (group) group.push(cell);
    else groups.set(cell[key], [cell]);
  }
  for (const group of groups.values()) group.sort((a, b) => a[order] - b[order]);
  return [...groups].sort(([a], [b]) => a - b);
}

/** The position of the first item that does not come before the limit. */
function firstFrom<T>(items: readonly T[], limit: number, value: (item: T) => number): number {
  let start = 0,
    end = items.length;
  while (start < end) {
    const middle = (start + end) >> 1;
    if (value(items[middle]!) < limit) start = middle + 1;
    else end = middle;
  }
  return start;
}

function cellIndex(sheet: Worksheet) {
  const cells = [...sheet.cellsWithin(new Range(1, 1, MAX_ROWS, MAX_COLUMNS))];
  const rows = lines(cells, 'row', 'col'),
    columns = lines(cells, 'col', 'row');
  return function* (range: Range, examine: () => void): Generator<Cell> {
    const { top, left, bottom, right } = range;
    const span = (all: Line[], from: number, to: number) => ({
      all,
      start: firstFrom(all, from, ([key]) => key),
      end: firstFrom(all, to + 1, ([key]) => key),
    });
    let picked = span(rows, top, bottom),
      order: 'row' | 'col' = 'col',
      [from, to] = [left, right];
    const across = span(columns, left, right);
    if (across.end - across.start < picked.end - picked.start)
      [picked, order, from, to] = [across, 'row', top, bottom];
    for (let line = picked.start; line < picked.end; line++) {
      const [, group] = picked.all[line]!;
      examine();
      for (let i = firstFrom(group, from, (cell) => cell[order]); i < group.length; i++) {
        const cell = group[i]!;
        if (cell[order] > to) break;
        examine();
        yield cell;
      }
    }
  };
}

// Merges come first, so that a link on a merged range goes to its master.
function readLinks(
  links: readonly XmlNode[],
  rels: Relationships,
  sheet: Worksheet,
  decoder: ReturnType<typeof rowDecoder>,
  budget: Budget,
): void {
  // Ranges can overlap without end. Bound what all of them examine.
  let spanned = 0;
  const examine = () => budget.check('maxCells', ++spanned);
  // Built once. A cell that a later link creates already has that link.
  let existing: ReturnType<typeof cellIndex> | undefined;
  for (const link of links)
    optional(() => {
      const { attrs } = link;
      const range = Range.parseCorners(attrs.ref ?? invalid());
      const target = {
        hyperlink: linkTarget(rels, link),
        ...(attrs.tooltip !== undefined && { tooltip: decodeText(attrs.tooltip) }),
      };
      const apply = (cell: Cell) => {
        if (cell.master !== cell) return;
        const value = cell.value ?? '';
        // The first of two links owns the cell. A formula stays beside its link.
        if (isHyperlinkLabel(value)) cell.loadValue({ text: value, ...target });
        else if (cell.type === ValueType.Formula) cell.loadValue({ ...value, ...target });
      };
      const { top, left, bottom, right, count } = range;
      // Only a cell already counted by the row decoder can carry a single link.
      // A relationship alone must never materialize another row or cell.
      if (count === 1) return apply(decoder.linkedCell(top, left) ?? invalid());
      budget.checkpoint();
      if (count > filledLinkArea) {
        existing ??= cellIndex(sheet);
        for (const cell of existing(range, examine)) apply(cell);
        return;
      }
      for (let row = top; row <= bottom; row++)
        for (let col = left; col <= right; col++) {
          examine();
          let cell = decoder.linkedCell(row, col);
          if (!cell) {
            budget.take('maxCells');
            cell = sheet.getCell(row, col);
          }
          apply(cell);
        }
    });
}

export function readSheet(pkg: Package, path: string, sheet: Worksheet, context: Context): void {
  const { date1904, budget } = context;
  const openData = () => rowDecoder(sheet, { ...context, skipBlanks: true, keepsRows: true });
  let decoder = openData();
  let data: XmlNode | undefined;
  const rels = pkg.relationships(path);
  const skipData = budget.ignores('sheetData');
  let rows = 0,
    cells = 0,
    stored = 0;
  const root = pkg.read(path, 'worksheet', (node, parent, section) => {
    if (section.uri !== spreadsheet || !sections.has(section.name)) return true;
    if (
      node.name === 'cfRule' &&
      parent.name === 'conditionalFormatting' &&
      node.uri === parent.uri &&
      (node.uri === spreadsheet || node.uri === x14)
    )
      budget.take('maxConditionalRules');
    if (node.uri === spreadsheet && parent.uri === spreadsheet) {
      if (node.name === 'c' && parent.name === 'row') {
        budget.take('maxCells');
        stored++;
      }
      if (node.name === 'row' && parent.name === 'sheetData') budget.take('maxRows');
    }
    if (budget.ignores(section.name)) {
      // Keep the linked drawing references below.
      if (section.name !== 'drawing' && section.name !== 'legacyDrawing') return true;
    }
    if (section.name === 'sheetData') {
      if (section !== data) {
        // The last of several sections replaces the others, as in ExcelJS.
        if (data) {
          sheet.discardRows();
          decoder = openData();
        }
        data = section;
      }
      if (node === section) return true;
      if (parent !== section) {
        if (node.name === 'c' && parent.name === 'row') budget.checkCols(++cells);
        return false;
      }
      cells = 0;
      if (node.name === 'row' && node.uri === spreadsheet) {
        budget.checkRows(++rows);
        decoder.row(node);
      }
      return true;
    }
    if (node.uri !== spreadsheet || parent.uri !== spreadsheet) return false;
    if (node.name === 'extLst' && parent.name === 'cfRule' && budget.ignores('extLst')) return true;
    return false;
  });
  decoder.finish();
  const columns = children(root, 'cols').at(-1);
  if (columns) decoder.columns(columns);
  for (const group of context.readConditionals(root, budget))
    sheet.conditionalFormattings.push(group);
  readProperties(root, sheet);
  const protection = child(root, 'sheetProtection');
  if (protection) sheet.loadProtection(readProtection(protection));
  sheet.pageSetup = readPage(root);
  const breaks = child(root, 'rowBreaks');
  if (breaks) for (const brk of readBreaks(breaks)) sheet.rowBreaks.push(brk);
  const ignored = child(root, 'ignoredErrors');
  if (ignored) sheet.ignoredErrors = readIgnoredErrors(ignored, budget);
  const views = child(root, 'sheetViews');
  if (views) {
    sheet.views = readSheetViews(views);
    const grid = sheet.views[0]?.showGridLines;
    if (grid !== undefined) sheet.properties.showGridLines = grid;
  }
  const filter = child(root, 'autoFilter');
  if (filter) optional(() => readFilter(sheet, filter, child(root, 'sheetPr')?.attrs.filterMode));
  // The ordinary element comes last, so it wins for the cells both describe.
  const validations = budget.ignores('dataValidations')
    ? []
    : extendedValidations(child(root, 'extLst'));
  const validation = child(root, 'dataValidations');
  if (validation) validations.push(validation);
  for (const node of validations) readValidations(node, sheet.dataValidations, date1904, budget);
  const header = child(root, 'headerFooter');
  sheet.headerFooter = header ? readHeaderFooter(header) : {};
  const merges = child(root, 'mergeCells');
  if (merges)
    for (const merge of children(merges, 'mergeCell')) {
      budget.take('maxMerges');
      budget.checkpoint();
      const ref = merge.attrs.ref ?? invalid();
      // ExcelJS reduces other text, such as #REF!, to some cell.
      if (!cellRange.test(ref)) continue;
      const range = Range.parseCorners(ref);
      const lines = ({ top, bottom }: Range) => Math.min(bottom - top, rows) / 10;
      // Merging looks at each row of the range, and at each cell of the shared formulas
      // that lose their master. Ten rows or three cells take about as long as an element.
      const reach = decoder.hasGroups && new CoveredGroups(sheet.cellsWithin(range), range).reach;
      const work = reach ? lines(reach) + Math.min(reach.count, stored) / 3 : 0;
      budget.take('maxElements', Math.floor(lines(range) + work));
      sheet.mergeLoadedCells(range, (formula) => budget.take('maxText', formula.length));
    }
  const links = child(root, 'hyperlinks');
  if (links && !skipData) readLinks(children(links, 'hyperlink'), rels, sheet, decoder, budget);

  const background = context.imageIds.get(linkedPart(rels, child(root, 'picture'), 'image') ?? '');
  const drawing = linkedPart(rels, child(root, 'drawing'), 'drawing');
  const { images, drawings } =
    drawing === undefined || budget.ignores('drawing')
      ? { images: [], drawings: [] }
      : readDrawings(sheet, pkg, drawing, context);
  sheet.loadImages(images, background);
  const pivotTables = context.keptParts.pivotTables(rels);
  if (drawings.length || pivotTables.length)
    sheet.loadPreserved({
      ...(drawings.length && { drawings }),
      ...(pivotTables.length && { pivotTables }),
    });
  const headers = linkedPart(rels, child(root, 'legacyDrawingHF'), 'vmlDrawing');
  const shapes = headers === undefined ? undefined : pkg.headerDrawing(headers);
  const pictures = shapes && pkg.optionalRelationships(headers!);
  if (pictures) readHeaderPictures(sheet, shapes, pictures, context.imageIds);
  const comments = first(rels, 'comments');
  if (comments && !skipData) {
    const records = pkg.read(comments, 'comments', (node) => {
      if (node.name === 'comment') budget.take('maxNotes');
      return false;
    });
    const shapes = linkedPart(rels, child(root, 'legacyDrawing'), 'vmlDrawing');
    readNotes(sheet, records, shapes === undefined ? undefined : pkg.noteDrawing(shapes));
  }
  const parts = child(root, 'tableParts');
  if (parts)
    for (const item of children(parts, 'tablePart')) {
      budget.take('maxTables');
      const target = linkedPart(rels, item, 'table');
      if (target === undefined) continue;
      const part = pkg.read(target, 'table');
      optional(() => {
        const metadata = readTable(part, budget, context.differentials);
        const range = tableBounds(metadata);
        const keys = [metadata.name.toLowerCase(), metadata.displayName.toLowerCase()];
        if (keys.some((key) => context.tableNames.has(key))) invalid();
        sheet.importTable(tableFromGrid(sheet, metadata, range, () => budget.checkpoint()));
        for (const key of keys) context.tableNames.add(key);
      });
    }
}

function readFilter(sheet: Worksheet, node: XmlNode, mode: string | undefined): void {
  sheet.autoFilter = node.attrs.ref ?? invalid();
  const ref = filterRange(sheet.autoFilter);
  if (!node.children.length && mode === undefined) return;
  // The range stays usable without criteria or sort keys that have no model.
  const range = Range.parse(ref);
  const sort = child(node, 'sortState');
  const sortState = sort && optional(() => copySortState(readSortState(sort), range));
  restoreFilterCriteria(sheet, {
    ...(mode !== undefined && { filterMode: mode === '1' || mode === 'true' }),
    ref,
    ...(sortState && { sortState }),
    columns: readFilterColumns(node, range.right - range.left + 1),
  });
}
