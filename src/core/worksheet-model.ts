import { mapOnce } from './model-copy.js';
import {
  localNameValues,
  type DefinedNameValues,
  localDefinedNames,
  restoreLocalNames,
  type LocalDefinedName,
} from './defined-names.js';
import type { Worksheet, WorksheetState } from './worksheet.js';
import {
  copyOutlineSettings,
  prepareSheetProperties,
  type WorksheetProperties,
} from './properties.js';
import {
  pageSetupModel,
  importedBreak,
  type Margins,
  type PageSetup,
  type PageSetupModelInput,
  type RowBreak,
} from './page-setup.js';
import {
  filterCriteria,
  filterRange,
  restoreFilterCriteria,
  type AutoFilter,
  type AutoFilterCriteria,
} from './filter.js';
import {
  captureHeaderFooter,
  headerImageIds,
  withoutForeignPictures,
  type HeaderFooter,
} from './header-footer.js';
import { normalizeViews, type WorksheetView } from './views.js';
import {
  checkedTableStyle,
  registerTableNames,
  type TableProperties,
  type TableStyleCopies,
  type TableStyleProperties,
} from './table.js';
import type { ColumnDefinition } from './column.js';
import {
  captureEditorStyle,
  captureModelStyle,
  captureRuleStyle,
  captureTableStyle,
  restoreEditorStyle,
  restoreLinkedStyle,
  restoreTableStyle,
  ModelContext,
  type CaptureContext,
  type CellModel,
  type RestoreContext,
  type ModelStyle,
  type RowModel,
  restoreModelStyle,
} from './cell-model.js';
import { plainRules, type DataValidation } from './validation.js';
import { barColorKeys } from './visual-rules.js';
import { styleKeys, type Color } from './style.js';
import { tableBounds, tableFromGrid, type GridTable } from './table-import.js';
import { defaultCellLimit } from './limits.js';
import type { EditableStyle } from './field-editor.js';
import { conditionalGroup } from './conditional-formatting.js';
import type { IgnoredError } from './ignored-errors.js';
import { checkedProtection, type SheetProtection } from './protection.js';
import { checkColumn, checkRow, parseAddress } from './address.js';
import { Range } from './range.js';
import { ValueType } from './enums.js';
import { ownValue, type CellValue } from './value.js';
import {
  type Media,
  type ImagePlacementModel,
  imageFields,
  placement,
  placementModel,
} from './image.js';
import { chartModel, restoreChart, type ChartModel } from './chart.js';
import { isShape, restoreShape, shapeModel, type ShapeModel } from './shape.js';
import { copyPreserved } from './preserved-model.js';
import type { PreservedContent } from './preserved.js';
import { restorePivotTables, type NewPivotTable, type PivotTableOptions } from './pivot-table.js';

type SheetMedia = { type: 'background'; imageId: number } | ImagePlacementModel;
type ColumnModel = ColumnDefinition & { min: number; max: number; style?: ModelStyle };
export interface WorksheetModel extends DefinedNameValues {
  id: number;
  name: string;
  state: WorksheetState;
  properties: WorksheetProperties;
  pageSetup: Partial<PageSetup>;
  headerFooter: HeaderFooter;
  rowBreaks: RowBreak[];
  ignoredErrors?: IgnoredError[];
  views: WorksheetView[];
  autoFilter: AutoFilter | null;
  autoFilterCriteria?: AutoFilterCriteria;
  localDefinedNames?: LocalDefinedName[];
  media: SheetMedia[];
  merges: string[];
  mergeCells?: string[];
  /** Original shared styles for merge followers without individual cell records. */
  sharedMergeStyles?: { ref: string; style: CellModel['style'] }[];
  /** Positions left by unmerge, excluding any effect on occupied counts. */
  clearedRanges?: string[];
  rows: RowModel[];
  cols?: ColumnModel[];
  /** Complete ordered bindings when definitions alone would change keyed row writes. */
  columnKeys?: [key: string, column: number][];
  tables: TableProperties<CellValue>[];
  dataValidations: Record<string, DataValidation | undefined>;
  conditionalFormattings: Worksheet['conditionalFormattings'];
  sheetProtection: SheetProtection | null;
  /** The charts that `addChart` made. Those of a loaded file are in `preserved`. */
  charts?: ChartModel[];
  /** The shapes that `addShape` made. */
  shapes?: ShapeModel[];
  /** Charts, shapes and pivot tables of a loaded file. ExcelTS writes them again but does not
   * interpret them. The structure can change between versions. */
  preserved?: PreservedContent;
  /** Added pivot tables. Those of a loaded file are in `preserved`. */
  pivotTables?: NewPivotTable[];
}

// ExcelJS may attach a local number format ID to a rule or column during export.
type WrittenStyle<T> = T & { style?: ModelStyle };
type TableInput = (Omit<TableProperties, 'columns'> | Omit<GridTable, 'columns'>) & {
  columns: readonly WrittenStyle<TableProperties['columns'][number]>[];
};
export type WorksheetModelInput = Omit<
  WorksheetModel,
  | 'tables'
  | 'rowBreaks'
  | 'conditionalFormattings'
  | 'pageSetup'
  | 'preserved'
  | 'pivotTables'
  | 'charts'
  | 'shapes'
> & {
  charts?: ChartModel[] | null | undefined;
  shapes?: ShapeModel[] | null | undefined;
  preserved?: PreservedContent | null | undefined;
  pivotTables?: readonly PivotTableOptions[] | null | undefined;
  pageSetup: PageSetupModelInput;
  rowBreaks: (Omit<RowBreak, 'min'> & { min?: number })[];
  tables: TableInput[];
  conditionalFormattings: (Omit<Group, 'rules'> & {
    rules: (Rule & { style?: { numFmtId?: number } })[];
  })[];
};

// ExcelJS declares only the settings portion of a worksheet snapshot and
// calls its placements Media[]. Live snapshots carry these extra sections.
type RuntimeSections =
  'rows' | 'tables' | 'dataValidations' | 'conditionalFormattings' | 'sheetProtection';
type TabIdentity = 'id' | 'name' | 'state';
export type WorksheetModelAssignment = Omit<
  WorksheetModelInput,
  TabIdentity | RuntimeSections | 'media'
> &
  Partial<Pick<WorksheetModelInput, RuntimeSections>> & {
    id?: number | undefined;
    name?: string | undefined;
    state?: WorksheetState | undefined;
    media: SheetMedia[] | Media[];
  };

function checkPlacements(media: SheetMedia[] | Media[]): asserts media is SheetMedia[] {
  for (const item of media) {
    if (!('imageId' in item)) throw new TypeError('Worksheet media requires a registered image ID');
  }
}

/** A model that structuredClone accepts, also with the live rules of a worksheet. */
export function cloneableModel<T extends Partial<Pick<WorksheetModel, 'dataValidations'>>>(
  model: T,
): T {
  const { dataValidations } = model;
  return dataValidations ? { ...model, dataValidations: plainRules(dataValidations) } : model;
}

/** A model without loaded pictures of another workbook. A clone would not know where they come
 * from, so this goes first. */
export function withOwnPictures<T extends WorksheetModelAssignment>(
  model: T,
  book: Worksheet['workbook'],
): T {
  const copy = { ...model };
  if (model.headerFooter) copy.headerFooter = withoutForeignPictures(model.headerFooter, book);
  if (model.rows)
    copy.rows = model.rows.map((row) => {
      const cells = row?.cells?.map((cell) => {
        const changed: Partial<typeof cell> = {};
        // A link keeps its label, which can be a picture, in the text.
        for (const key of ['value', 'text'] as const) {
          const own = ownValue(cell?.[key], book);
          if (own !== cell?.[key]) Object.assign(changed, { [key]: own });
        }
        return Object.keys(changed).length ? { ...cell, ...changed } : cell;
      });
      return cells ? { ...row, cells } : row;
    });
  if (model.tables)
    copy.tables = model.tables.map((table) =>
      table.rows
        ? { ...table, rows: table.rows.map((row) => row.map((value) => ownValue(value, book))) }
        : table,
    );
  return copy;
}

export function worksheetAssignment(
  source: WorksheetModelAssignment,
  tab: Pick<WorksheetModel, TabIdentity>,
): WorksheetModelInput {
  const media = source.media ?? [];
  checkPlacements(media);
  return {
    ...source,
    ...tab,
    media,
    rows: source.rows ?? [],
    tables: source.tables ?? [],
    dataValidations: source.dataValidations ?? {},
    conditionalFormattings: source.conditionalFormattings ?? [],
    sheetProtection: source.sheetProtection ?? null,
  };
}

export function checkWorksheetId(id: number): void {
  if (!Number.isInteger(id) || id < 1 || id > 0xffffffff)
    throw new RangeError('Invalid worksheet ID');
}

// A column's declared key and the worksheet's active bindings can differ.
// Keep ordinary models editable through cols alone. An explicit empty list
// means that all declared keys have been removed.
function columnKeyModel(sheet: Worksheet, columns: Worksheet['columns']) {
  const defaults: Record<string, number> = Object.create(null);
  let declarations = 0;
  for (const column of columns) {
    if (column.key === undefined) continue;
    declarations++;
    defaults[column.key] = column.number;
  }
  const names = Object.keys(defaults);
  const entries: [string, number][] = [];
  sheet.eachColumnKey((column, key) => {
    if (!column) throw new RangeError('Missing column key target');
    entries.push([key, column.number]);
  });
  // A deleted key can later be declared on a second column. Only the
  // registry can distinguish the current owner in this case.
  if (
    declarations === names.length &&
    entries.length === names.length &&
    entries.every(([key, number], index) => key === names[index] && defaults[key] === number)
  )
    return {};
  return { columnKeys: entries };
}

type RuleList = WorksheetModel['conditionalFormattings'];
type Group = RuleList[number];
type Rule = Group['rules'][number];
type RuleLinks = {
  style?: EditableStyle;
  color?: Color | Color[];
} & Partial<Record<(typeof barColorKeys)[number], Color>>;

// Select the supported print fields once per object. Different page setups
// can share just their margins, including when passed as creation options.
function sheetSettings(
  sheets: readonly (Worksheet | WorksheetModelInput)[],
  mode: 'capture' | 'restore',
) {
  const margins = new WeakMap<Margins, Margins>();
  const setup = mapOnce<PageSetupModelInput, Partial<PageSetup>>((value) =>
    pageSetupModel(value, mode, margins),
  );
  const header = mapOnce<HeaderFooter>(captureHeaderFooter);
  return sheets.map((sheet) => ({
    pageSetup: setup(sheet.pageSetup ?? {}),
    headerFooter: header(sheet.headerFooter ?? {}),
    views: sheet.views ?? [],
    autoFilter: sheet.autoFilter ?? null,
  }));
}

// Clone the non-style data together so thresholds and formula arrays stay
// shared. Styles go through the same identity maps as cells and columns.
function conditionalModels<T extends CaptureContext | RestoreContext>(
  lists: RuleList[],
  context: T,
  mapStyle: (style: ModelStyle, context: T) => EditableStyle,
) {
  const colors = mapOnce<Color[]>((items) => items.map((color) => context.modelColor(color)));
  const links = new Map<Rule, RuleLinks>();
  const rule = mapOnce<Rule>((source) => {
    const copy = { ...source };
    const shared: RuleLinks = {};
    if (copy.style) {
      // Both mappers reduce a number format record to its code.
      shared.style = mapStyle(copy.style as ModelStyle, context);
      delete copy.style;
    }
    if (copy.type === 'colorScale' && copy.color) {
      shared.color = colors(copy.color);
      delete copy.color;
    }
    if (copy.type === 'dataBar') {
      for (const key of ['color', ...barColorKeys] as const) {
        const value = copy[key];
        if (value !== undefined) {
          shared[key] = context.modelColor(value);
          delete copy[key];
        }
      }
    }
    if (Object.keys(shared).length) links.set(copy, shared);
    return copy;
  });
  const rules = mapOnce<Group['rules']>((items) => items.map(rule));
  const group = mapOnce<Group>((source) => {
    const copy = { ...source };
    copy.rules = rules(copy.rules);
    return copy;
  });
  const list = mapOnce<RuleList>((items) => items.map(group));
  const groups = lists.map(list);
  // The cloned index points into the cloned groups. Reattach each style
  // once even when a rule occurs in more than one group.
  const detached = structuredClone({ groups, linked: [...links.keys()] });
  let i = 0;
  for (const fields of links.values()) Object.assign(detached.linked[i++]!, fields);
  return detached.groups;
}

// A tab color can also appear in a font, fill, border or rule. Attach
// properties after cloning the plain settings to retain that color link.
function propertyModels(context: CaptureContext | RestoreContext) {
  const copies = {
    outline: mapOnce(copyOutlineSettings),
    color: (input: Color) => context.modelColor(input),
  };
  const copy = mapOnce<Partial<WorksheetProperties>, WorksheetProperties>((input) => ({
    ...prepareSheetProperties(input, copies).captured,
  }));
  return (input: Partial<WorksheetProperties> = {}) => copy(input);
}

// Prepare each group across the whole workbook before walking individual
// sheets. Views and filters share plain records. Rule styles can also be
// shared with cells and columns, so they use the transfer's style context.
export function captureSheetSettings(sheets: readonly Worksheet[], context: CaptureContext) {
  const rules = conditionalModels(
    sheets.map((sheet) => sheet.conditionalFormattings),
    context,
    captureRuleStyle,
  );
  const tableNames = new Set<string>();
  const tableStyles: TableStyleCopies = {
    appearance: mapOnce<TableStyleProperties>(checkedTableStyle),
    column: mapOnce((style) => captureTableStyle(style, context)),
  };
  const pictures = { extent: mapOnce(imageFields.extent), link: mapOnce(imageFields.link) };
  const captured = sheetSettings(sheets, 'capture');
  const records = structuredClone(captured);
  const properties = propertyModels(context);
  for (const [i, record] of records.entries()) {
    const { workbook } = sheets[i]!;
    // Already a copy. A clone would not know where its pictures come from.
    record.headerFooter = withoutForeignPictures(captured[i]!.headerFooter, workbook);
    for (const id of headerImageIds(record.headerFooter)) workbook.checkImage(id);
  }
  return records.map((settings, i) => ({
    ...settings,
    media: Array.from(sheets[i]!.mediaEntries(), (entry): SheetMedia => {
      sheets[i]!.workbook.checkImage(entry.imageId);
      if (entry.type === 'background') return { type: entry.type, imageId: entry.imageId };
      return placementModel(entry, pictures);
    }),
    tables: sheets[i]!.getTables().map((table) => table.captureModel(tableNames, tableStyles)),
    properties: properties(sheets[i]!.properties),
    conditionalFormattings: rules[i]!,
  }));
}

// ExcelJS-loaded differential styles use null for omitted fields and an
// {id, formatCode} record for number formats. Leave native style objects
// intact so their links to other style owners survive the transfer.
function differentialStyle(input: ModelStyle): ModelStyle {
  const format: unknown = input.numFmt;
  if (typeof format !== 'object' && !styleKeys.some((key) => input[key] === null)) return input;
  const style = { ...input };
  for (const key of styleKeys) if (style[key] === null) delete style[key];
  if (format !== null && typeof format === 'object') {
    if (!('formatCode' in format) || typeof format.formatCode !== 'string')
      throw new TypeError('Invalid differential number format');
    style.numFmt = format.formatCode;
  }
  return style;
}

export function restoreSheetSettings(
  sheets: readonly WorksheetModelInput[],
  context: RestoreContext,
) {
  const differential = mapOnce(differentialStyle);
  const rules = conditionalModels(
    sheets.map((sheet) => sheet.conditionalFormattings ?? []),
    context,
    (style, owner) => restoreLinkedStyle(differential(style), owner),
  );
  // Stage table styles before cells. The input clone already detached
  // appearance records and preserved links across the workbook.
  const columnStyle = mapOnce((style: ModelStyle) =>
    restoreTableStyle(differential(style), context),
  );
  function tableColumns(table: TableProperties | GridTable) {
    return table.columns.map((column) =>
      column.style ? { ...column, style: columnStyle(column.style) } : column,
    );
  }
  // Charge each missing grid before walking any rows, including across sheets.
  let remaining = defaultCellLimit;
  function stageTable(table: TableProperties | GridTable) {
    if (table.ref !== undefined || table.rows !== undefined) {
      parseAddress(table.ref);
      if (!Array.isArray(table.rows)) throw new TypeError('Expected table rows');
      return { draft: { ...table, columns: tableColumns(table) } };
    }
    const range = tableBounds(table);
    remaining -= range.count;
    if (remaining < 0) throw new RangeError('Model table cell limit exceeded');
    return { grid: { ...table, columns: tableColumns(table) }, range };
  }
  const properties = propertyModels(context);
  return sheetSettings(sheets, 'restore').map((settings, i) => ({
    ...settings,
    tables: (sheets[i]!.tables ?? []).map(stageTable),
    properties: properties(sheets[i]!.properties),
    conditionalFormattings: rules[i]!,
  }));
}

export function worksheetModel(
  sheet: Worksheet,
  context: CaptureContext = new ModelContext(),
  settings = captureSheetSettings([sheet], context)[0]!,
): WorksheetModel {
  const criteria = filterCriteria(sheet);
  const localNames = localDefinedNames(sheet);
  const columns = sheet.storedColumns();
  const clearedRanges = sheet.clearedRanges;
  const snapshot = structuredClone({
    id: sheet.id,
    name: sheet.name,
    state: sheet.state,
    rowBreaks: sheet.rowBreaks,
    ...(sheet.ignoredErrors.length && { ignoredErrors: sheet.ignoredErrors }),
    ...(criteria && { autoFilterCriteria: criteria }),
    ...(localNames && { localDefinedNames: localNames }),
    ...localNameValues(sheet),
    merges: sheet.mergedRanges.map((r) => r.range),
    ...(clearedRanges.length && { clearedRanges }),
    ...columnKeyModel(sheet, columns),
    sheetProtection: sheet.sheetProtection,
  });
  // Keep the detached editors in the same graph as the row and column styles.
  const sharedMergeStyles = Array.from(sheet.sharedMergeStyles(), ({ ref, editor }) => ({
    ref,
    style: captureEditorStyle(editor, context),
  }));
  // Keep implicit pane origins implicit across an in-memory model transfer.
  normalizeViews(settings.views);
  const preserved =
    sheet.preserved &&
    copyPreserved(
      sheet.preserved,
      context.keptParts,
      (id) => sheet.workbook.checkImage(id),
      structuredClone<ImagePlacementModel>,
    );
  const charts: ChartModel[] = [];
  const shapes: ShapeModel[] = [];
  for (const [object, index] of sheet.addedObjects())
    if (isShape(object))
      shapes.push({ ...shapeModel(object, sheet), index, charts: charts.length });
    else charts.push({ ...chartModel(object, sheet), index });
  if (settings.autoFilter !== null) filterRange(settings.autoFilter);
  for (const group of settings.conditionalFormattings) conditionalGroup(group);
  return {
    ...snapshot,
    ...settings,
    // Rules are already detached and can be shared with other worksheets.
    dataValidations: sheet.dataValidations.snapshot(context.validations),
    mergeCells: snapshot.merges,
    ...(charts.length && { charts }),
    ...(shapes.length && { shapes }),
    ...(preserved && { preserved }),
    ...(sheet.newPivotTables.length && {
      pivotTables: structuredClone([...sheet.newPivotTables]),
    }),
    ...(sharedMergeStyles.length && { sharedMergeStyles }),
    // The same detached style may occur in both a column and a cell.
    cols: columns.map((c) => ({
      ...c.metadataSnapshot,
      style: captureModelStyle(c, context),
      min: c.number,
      max: c.number,
    })),
    rows: sheet.allocatedRows().flatMap((row) => row.captureModel(context) ?? []),
  };
}

function restoreRows(sheet: Worksheet, model: WorksheetModelInput, context: RestoreContext) {
  const seen = new Set<number>();
  const links: CellModel[] = [];
  for (const row of model.rows ?? []) {
    checkRow(row.number);
    if (seen.has(row.number)) throw new RangeError('Duplicate row in worksheet model');
    seen.add(row.number);
    const cells = row.cells.map((cell) => {
      if (cell.type !== ValueType.Merge) return cell;
      links.push(cell);
      return { address: cell.address, type: ValueType.Null, style: cell.style };
    });
    sheet.getRow(row.number).applyModel({ ...row, cells }, context);
  }
  for (const ref of model.merges ?? model.mergeCells ?? [])
    sheet.mergeCellsWithoutStyle(Range.parseCorners(ref));
  if (model.sharedMergeStyles !== undefined) {
    if (!Array.isArray(model.sharedMergeStyles)) throw new TypeError('Invalid merge styles');
    const remaining = new Map(
      sheet.mergedRanges.filter((r) => r.count > 1).map((r) => [r.range, r]),
    );
    for (const entry of model.sharedMergeStyles) {
      const range = remaining.get(entry?.ref);
      if (!range) throw new RangeError('Invalid or duplicate merge style range');
      remaining.delete(entry.ref);
      const style = entry.style;
      if (!style || typeof style !== 'object' || Array.isArray(style))
        throw new TypeError('Invalid merge style');
      sheet.getCell(range.top, range.left).attachMergeStyle(restoreEditorStyle(style, context));
    }
  }
  // ExcelJS uses the same merge record for rectangle followers and
  // direct links, even if the master appears in a later row.
  for (const { address, master, directMerge } of links) {
    if (!master) throw new RangeError('Missing merge master');
    if (directMerge !== undefined && directMerge !== 'shared' && directMerge !== 'independent')
      throw new RangeError('Invalid direct merge style');
    const cell = sheet.findCell(address);
    if (!cell) throw new RangeError('Missing merge cell');
    if (cell.master !== cell) {
      if (directMerge !== undefined || cell.master.address !== master)
        throw new RangeError('Invalid merge master');
      cell.joinMergeStyle();
      continue;
    }
    const { row, col } = parseAddress(master);
    const anchor = sheet.findCell(row, col);
    if (!anchor) throw new RangeError('Missing direct merge cell');
    // For unmarked links keep the styles already restored by the model
    // context. They share an editor precisely when the input styles alias.
    cell.merge(anchor, directMerge !== 'shared');
  }
}

export function applyWorksheetModel(
  sheet: Worksheet,
  model: WorksheetModelInput,
  checkImage: (id: number) => void,
  targets: ReadonlyMap<number, Worksheet>,
  context: RestoreContext = new ModelContext(),
  settings = restoreSheetSettings([model], context)[0]!,
): void {
  restoreLocalNames(sheet, model.localDefinedNames, model, targets);
  sheet.state = model.state ?? 'visible';
  sheet.properties = settings.properties;
  sheet.pageSetup = settings.pageSetup;
  for (const id of headerImageIds(settings.headerFooter)) checkImage(id);
  sheet.headerFooter = settings.headerFooter;
  sheet.replaceViews(settings.views);
  sheet.autoFilter = settings.autoFilter ?? undefined;
  if (model.autoFilterCriteria !== undefined)
    restoreFilterCriteria(sheet, model.autoFilterCriteria);
  for (const item of model.rowBreaks ?? []) sheet.rowBreaks.push(importedBreak(item));
  sheet.ignoredErrors = model.ignoredErrors;
  if (model.sheetProtection) sheet.loadProtection(checkedProtection(model.sheetProtection));
  let last = 0;
  const columns: ColumnDefinition[] = [];
  for (const c of model.cols ?? []) {
    checkColumn(c.min);
    checkColumn(c.max);
    if (c.min <= last || c.max < c.min) throw new RangeError('Invalid worksheet column range');
    const { style: _style, ...definition } = c;
    for (let i = c.min; i <= c.max; i++) columns[i - 1] = definition;
    last = c.max;
  }
  sheet.loadColumns(columns, model.columnKeys);
  for (const c of model.cols ?? []) {
    if (c.style === undefined) continue;
    for (let i = c.min; i <= c.max; i++) {
      const column = sheet.getColumn(i);
      column.attachStyle(restoreModelStyle(column, c.style, context));
    }
  }
  restoreRows(sheet, model, context);
  if (model.clearedRanges !== undefined) sheet.loadClearedRanges(model.clearedRanges);
  for (const [ref, rule] of Object.entries(model.dataValidations ?? {}))
    sheet.dataValidations.importRange(ref, rule, context.validations);
  sheet.conditionalFormattings = settings.conditionalFormattings;
  for (const table of settings.tables)
    sheet.importTable(table.draft ?? tableFromGrid(sheet, table.grid, table.range));
  const images = [];
  for (const item of model.media ?? []) {
    checkImage(item.imageId);
    const imageId = Number(item.imageId);
    if (item.type === 'background') {
      images.push(Object.freeze({ type: 'background', imageId }));
    } else if (item.type === 'image') {
      images.push(placement(sheet, imageId, item.range, item.hyperlinks));
    } else throw new RangeError('Unknown worksheet media');
  }
  sheet.loadImages(images);
  const charts = model.charts ?? [];
  if (!Array.isArray(charts)) throw new TypeError('Expected an array of charts');
  for (const chart of charts) sheet.loadChart(...restoreChart(sheet, chart));
  const shapes = model.shapes ?? [];
  if (!Array.isArray(shapes)) throw new TypeError('Expected an array of shapes');
  for (const shape of shapes) sheet.loadShape(...restoreShape(sheet, shape));
  sheet.loadPreserved(
    model.preserved
      ? copyPreserved(
          model.preserved,
          context.keptParts,
          checkImage,
          ({ imageId, range, hyperlinks }) => {
            checkImage(imageId);
            return placement(sheet, imageId, range, hyperlinks).model;
          },
        )
      : undefined,
  );
  // They must not cover the merges, tables and pivot tables restored above.
  sheet.loadPivotTables(restorePivotTables(sheet, model.pivotTables));
}

export function checkTableNames(sheets: Iterable<Worksheet>): void {
  const used = new Set<string>();
  for (const sheet of sheets)
    for (const { metadata } of sheet.getTables())
      registerTableNames(used, metadata.name, metadata.displayName);
}
