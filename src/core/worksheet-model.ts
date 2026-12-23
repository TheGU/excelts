import {
  localNameValues,
  type DefinedNameValues,
  localDefinedNames,
  restoreLocalNames,
  type LocalDefinedName,
} from './defined-names.js';
import type { Worksheet, WorksheetState } from './worksheet.js';
import { sheetProperties, type WorksheetProperties } from './properties.js';
import { pageSetupModel, rowBreak, type PageSetup, type RowBreak } from './page-setup.js';
import {
  filterCriteria,
  restoreFilterCriteria,
  type AutoFilter,
  type AutoFilterCriteria,
} from './filter.js';
import { captureHeaderFooter, type HeaderFooter } from './header-footer.js';
import { normalizeViews, type WorksheetView } from './views.js';
import { registerTableNames, type TableProperties } from './table.js';
import type { ColumnDefinition } from './column.js';
import {
  captureModelStyle,
  ModelContext,
  type CaptureContext,
  type RestoreContext,
  type ModelStyle,
  type RowModel,
  restoreModelStyle,
} from './cell-model.js';
import type { DataValidation } from './validation.js';
import { conditionalGroup } from './conditional-formatting.js';
import { protectionSettings, type SheetProtection } from './protection.js';
import { checkColumn, checkRow, parseAddress } from './address.js';
import { Range } from './range.js';
import { ValueType } from './enums.js';
import { type ImagePlacementModel, placement } from './image.js';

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
  views: WorksheetView[];
  autoFilter: AutoFilter | null;
  autoFilterCriteria?: AutoFilterCriteria;
  localDefinedNames?: LocalDefinedName[];
  media: SheetMedia[];
  merges: string[];
  mergeCells?: string[];
  rows: RowModel[];
  cols?: ColumnModel[];
  /** Complete ordered bindings when definitions alone would change keyed row writes. */
  columnKeys?: [key: string, column: number][];
  tables: TableProperties[];
  dataValidations: Record<string, DataValidation | undefined>;
  conditionalFormattings: Worksheet['conditionalFormattings'];
  sheetProtection: SheetProtection | null;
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

export function worksheetModel(
  sheet: Worksheet,
  usedNames = new Set<string>(),
  context: CaptureContext = new ModelContext(),
  conditionalFormattings = structuredClone(sheet.conditionalFormattings),
): WorksheetModel {
  const media: SheetMedia[] = Array.from(sheet.mediaEntries(), (entry) => {
    sheet.workbook.checkImage(entry.imageId);
    if (entry.type === 'background') return { type: entry.type, imageId: entry.imageId };
    return entry.model;
  });
  const criteria = filterCriteria(sheet);
  const localNames = localDefinedNames(sheet);
  const columns = sheet.columns;
  const snapshot = structuredClone({
    id: sheet.id,
    name: sheet.name,
    state: sheet.state,
    properties: sheetProperties(sheet.properties),
    pageSetup: pageSetupModel(sheet.pageSetup),
    headerFooter: captureHeaderFooter(sheet.headerFooter),
    rowBreaks: sheet.rowBreaks,
    views: sheet.views,
    autoFilter: sheet.autoFilter ?? null,
    ...(criteria && { autoFilterCriteria: criteria }),
    ...(localNames && { localDefinedNames: localNames }),
    ...localNameValues(sheet),
    media,
    merges: sheet.mergedRanges.map((r) => r.range),
    ...columnKeyModel(sheet, columns),
    tables: sheet.getTables().map((table) => table.captureModel(usedNames)),
    sheetProtection: sheet.sheetProtection,
  });
  // Keep implicit pane origins implicit across an in-memory model transfer.
  normalizeViews(snapshot.views);
  for (const group of conditionalFormattings) conditionalGroup(group);
  return {
    ...snapshot,
    conditionalFormattings,
    // Rules are already detached and can be shared with other worksheets.
    dataValidations: sheet.dataValidations.snapshot(context.validations),
    mergeCells: snapshot.merges,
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

function checkedProtection(value: SheetProtection): SheetProtection {
  const { sheet, algorithmName, hashValue, saltValue, password, spinCount } = value;
  if (typeof sheet !== 'boolean') throw new TypeError('Invalid protection flag');
  const settings = protectionSettings(value);
  if (password !== undefined && !/^[a-f0-9]{1,4}$/i.test(password))
    throw new RangeError('Invalid worksheet verifier');
  if (algorithmName !== undefined || saltValue !== undefined || hashValue !== undefined) {
    const size = new Map([
      ['SHA-1', 20],
      ['SHA-256', 32],
      ['SHA-384', 48],
      ['SHA-512', 64],
    ]).get(algorithmName?.toUpperCase() ?? '');
    if (
      password !== undefined ||
      !size ||
      !hashValue ||
      !saltValue ||
      spinCount === undefined ||
      hashValue.length > 1024 ||
      saltValue.length > 1024 ||
      atob(hashValue).length !== size ||
      !atob(saltValue).length
    )
      throw new RangeError('Invalid worksheet verifier');
  }
  return Object.freeze({ ...value, ...settings });
}

function restoreRows(sheet: Worksheet, model: WorksheetModel, context: RestoreContext) {
  const seen = new Set<number>();
  const followers = new Map<string, string>();
  const direct: { address: string; master: string; independent: boolean }[] = [];
  for (const row of model.rows ?? []) {
    checkRow(row.number);
    if (seen.has(row.number)) throw new RangeError('Duplicate row in worksheet model');
    seen.add(row.number);
    const cells = row.cells.map((cell) => {
      if (cell.type !== ValueType.Merge) return cell;
      if (!cell.master) throw new RangeError('Missing merge master');
      if (cell.directMerge !== undefined) {
        if (!['shared', 'independent'].includes(cell.directMerge))
          throw new RangeError('Invalid direct merge style');
        direct.push({
          address: cell.address,
          master: cell.master,
          independent: cell.directMerge === 'independent',
        });
      } else followers.set(cell.address, cell.master);
      return { address: cell.address, type: ValueType.Null, style: cell.style };
    });
    sheet.getRow(row.number).applyModel({ ...row, cells }, context);
  }
  for (const ref of model.merges ?? model.mergeCells ?? [])
    sheet.mergeCellsWithoutStyle(Range.parse(ref));
  for (const { address, master, independent } of direct) {
    const { row, col } = parseAddress(master);
    const cell = sheet.findCell(address),
      anchor = sheet.findCell(row, col);
    if (!cell || !anchor) throw new RangeError('Missing direct merge cell');
    cell.merge(anchor, independent);
  }
  for (const [address, master] of followers) {
    const cell = sheet.findCell(address);
    if (!cell || cell.master === cell || cell.master.address !== master)
      throw new RangeError('Invalid merge master');
  }
}

export function applyWorksheetModel(
  sheet: Worksheet,
  model: WorksheetModel,
  checkImage: (id: number) => void,
  targets: ReadonlyMap<number, Worksheet>,
  context: RestoreContext = new ModelContext(),
): void {
  restoreLocalNames(sheet, model.localDefinedNames, model, targets);
  sheet.state = model.state ?? 'visible';
  sheet.pageSetup = pageSetupModel(model.pageSetup ?? {});
  sheet.headerFooter = captureHeaderFooter(model.headerFooter ?? {});
  sheet.replaceViews(model.views ?? []);
  sheet.autoFilter = model.autoFilter ?? undefined;
  if (model.autoFilterCriteria !== undefined)
    restoreFilterCriteria(sheet, model.autoFilterCriteria);
  for (const b of model.rowBreaks ?? []) sheet.rowBreaks.push(rowBreak(b.id, b.min, b.max, b.man));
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
  for (const [ref, rule] of Object.entries(model.dataValidations ?? {}))
    sheet.dataValidations.importRange(ref, rule, context.validations);
  // The caller already detached the input. Keep a shared list intact.
  sheet.conditionalFormattings = model.conditionalFormattings ?? [];
  for (const table of model.tables ?? []) {
    parseAddress(table.ref);
    sheet.importTable(table);
  }
  const images = [];
  for (const item of model.media ?? []) {
    checkImage(item.imageId);
    if (item.type === 'background') {
      images.push(Object.freeze({ type: 'background', imageId: item.imageId }));
    } else if (item.type === 'image') {
      images.push(placement(sheet, item.imageId, item.range, item.hyperlinks));
    } else throw new RangeError('Unknown worksheet media');
  }
  sheet.loadImages(images);
}

export function checkTableNames(sheets: Iterable<Worksheet>): void {
  const used = new Set<string>();
  for (const sheet of sheets)
    for (const { metadata } of sheet.getTables())
      registerTableNames(used, metadata.name, metadata.displayName);
}
