import { ValueType } from '../../core/enums.js';
import { checkRow, parseAddress } from '../../core/address.js';
import { loadedSheetName } from '../../core/sheet-name.js';
import {
  isHyperlinkLabel,
  snapshotValue,
  valueType,
  type FormulaResult,
} from '../../core/value.js';
import { fromSerial } from '../date.js';
import { printRange, titles } from '../names.js';
import { officeRelationship } from '../xml.js';
import { Budget, invalid, type XlsxReadOptions } from './budget.js';
import { resolveTarget } from './paths.js';
import type { PartName, Relationship } from './parts.js';
import { isDateStyle } from './styles.js';
import { expression, groupRange, sharedFormulas } from './values.js';
import type {
  Cell,
  Differential,
  Note,
  Sheet,
  Styled,
  XlsxReconcileModel,
} from './reconcile-model.js';

function lookup<T>(records: Record<string, T> | undefined, key: string): T {
  if (!records || !Object.hasOwn(records, key)) invalid('PACKAGE');
  return records[key] ?? invalid('PACKAGE');
}

function relationships(records: Relationship[] | undefined, budget: Budget) {
  const byId = new Map<string, Relationship>();
  for (const record of records ?? []) {
    budget.take('maxRelationships');
    if (!record.Id || !record.Target || byId.has(record.Id)) invalid('PACKAGE');
    byId.set(record.Id, record);
  }
  return (id: string, kind: string) => {
    const rel = byId.get(id);
    if (
      !rel ||
      officeRelationship(rel.Type) !== kind ||
      (kind !== 'hyperlink' && (rel.TargetMode ?? 'Internal') !== 'Internal')
    )
      invalid('PACKAGE');
    return rel.Target;
  };
}

function differential(model: XlsxReconcileModel, record: Differential) {
  if (record.dxfId === undefined) return;
  record.style = model.styles?.getDxfStyle?.(record.dxfId) ?? invalid();
  delete record.dxfId;
}

function bindValue(
  cell: Cell,
  model: XlsxReconcileModel,
  position: { row: number; col: number },
  shared: ReturnType<typeof sharedFormulas>,
) {
  const date1904 = model.properties?.date1904 ?? false;
  if (cell.type === ValueType.String && typeof cell.value === 'number') {
    if (!Number.isSafeInteger(cell.value) || cell.value < 0) invalid();
    const strings = model.sharedStrings ?? invalid();
    const value =
      'getString' in strings ? strings.getString(cell.value) : strings.values[cell.value];
    if (value === undefined) invalid();
    cell.value = value;
    if (typeof value !== 'string') cell.type = ValueType.RichText;
  }
  if (cell.style && isDateStyle(cell.style)) {
    if (cell.type === ValueType.Number && typeof cell.value === 'number') {
      cell.value = fromSerial(cell.value, date1904);
      if (cell.value instanceof Date) cell.type = ValueType.Date;
    }
    if (cell.type === ValueType.Formula && typeof cell.result === 'number')
      cell.result = fromSerial(cell.result, date1904);
  }
  if (cell.type !== ValueType.Formula) return;
  const { shareType, si, ref, formula: text } = cell;
  const formula = text && expression(text);
  if (formula) cell.formula = formula;
  if (shareType === 'array') cell.ref = groupRange(ref, position).shortRange;
  if (shareType !== 'shared') return;
  const value = shared(formula ?? '', { si: String(si), ref }, position);
  for (const key of ['si', 'shareType', 'ref', 'formula'] as const) delete cell[key];
  if (value) Object.assign(cell, value);
  else {
    // A follower without a master has no expression. Keep the value it computed.
    const result = (cell.result ?? null) as FormulaResult;
    delete cell.result;
    cell.type = valueType(result);
    cell.value = result;
  }
}

function bindRows(
  sheet: Sheet,
  model: XlsxReconcileModel,
  budget: Budget,
  notes: Map<string, Note>,
  links: Map<string, string>,
) {
  const style = (item: Styled) => {
    // As in ExcelJS, an index without a record leaves the item unstyled.
    const found = item.styleId && (model.styles ?? invalid()).getStyleModel(item.styleId);
    if (found) item.style = found;
  };
  for (const col of sheet.cols ?? []) {
    budget.take('maxColumns');
    style(col);
  }
  for (const group of sheet.conditionalFormattings ?? [])
    for (const rule of group.rules) {
      budget.take('maxConditionalRules');
      differential(model, rule);
    }
  const shared = sharedFormulas(budget);
  const numbers = new Set<number>();
  const rows = (sheet.rows ?? []).filter((row) => row != null);
  sheet.rows = rows;
  for (const row of rows) {
    budget.take('maxRows');
    budget.checkpoint();
    checkRow(row.number);
    if (numbers.has(row.number)) invalid();
    numbers.add(row.number);
    const columns = new Set<number>();
    style(row);
    row.style ??= {};
    delete row.styleId;
    const cells = (row.cells ?? []).filter((cell) => cell != null);
    row.cells = cells;
    for (const cell of cells) {
      budget.take('maxCells');
      const pos = parseAddress(cell.address);
      if (pos.row !== row.number || columns.has(pos.col)) invalid();
      columns.add(pos.col);
      style(cell);
      delete cell.styleId;
      bindValue(cell, model, pos, shared);
      const hyperlink = links.get(cell.address);
      if (hyperlink) {
        // The expression stays on the record. Its cached result becomes the text.
        const formula = cell.type === ValueType.Formula;
        const source = formula ? cell.result : cell.value;
        const text = (formula || cell.type === ValueType.Null) && source == null ? '' : source;
        if (!isHyperlinkLabel(text)) invalid('UNSUPPORTED');
        snapshotValue({ text, hyperlink });
        cell.text = text;
        cell.hyperlink = hyperlink;
        delete cell.value;
        delete cell.result;
        cell.type = ValueType.Hyperlink;
      }
      const comment = notes.get(cell.address);
      if (comment) cell.comment = comment;
    }
  }
}

function sheetRecords(sheet: Sheet, model: XlsxReconcileModel, budget: Budget) {
  const relations = model.worksheetRels?.[Number(sheet.sheetNo)];
  const target = relationships(relations, budget);
  const links = new Map<string, string>();
  for (const link of sheet.hyperlinks ?? []) links.set(link.address, target(link.rId, 'hyperlink'));
  const notes = new Map<string, Note>();
  const notePart = relations?.find((r) => officeRelationship(r.Type) === 'comments');
  const vmlPart = relations?.find((r) => officeRelationship(r.Type) === 'vmlDrawing');
  if (notePart) {
    const comments = lookup(model.comments, target(notePart.Id, 'comments')).comments;
    const shapes = vmlPart
      ? lookup(model.vmlDrawings, target(vmlPart.Id, 'vmlDrawing')).comments
      : [];
    for (const [i, note] of comments.entries()) {
      budget.take('maxNotes');
      if (shapes[i]) note.note = { ...note.note, ...shapes[i] };
      notes.set(note.ref, note);
    }
  }
  bindRows(sheet, model, budget, notes, links);
  delete sheet.hyperlinks;
  sheet.tables = (sheet.tables ?? []).map((ref) =>
    'rId' in ref ? lookup(model.tables, target(ref.rId, 'table')) : ref,
  );
  const imageId = (path: string) => {
    const file =
      /^xl\/media\/([^/]+)$/.exec(resolveTarget('xl/drawings/drawing.xml', path))?.[1] ??
      invalid('PACKAGE');
    const id = lookup(model.mediaIndex, file);
    if (!Number.isInteger(id) || !model.media?.[id]) invalid();
    return id;
  };
  sheet.media = [];
  if (sheet.drawing) {
    const path = target(sheet.drawing.rId, 'drawing');
    const name =
      /^xl\/drawings\/([\w-]+)\.xml$/.exec(resolveTarget('xl/worksheets/sheet.xml', path))?.[1] ??
      invalid('PACKAGE');
    const resolve = relationships(lookup(model.drawingRels, name), budget);
    for (const { picture, range } of lookup(model.drawings, name).anchors) {
      budget.take('maxImageAnchors');
      if (!picture) invalid('UNSUPPORTED');
      const hyperlinks = picture.hyperlinks;
      if (hyperlinks?.rId) {
        hyperlinks.hyperlink = resolve(hyperlinks.rId, 'hyperlink');
        snapshotValue({ text: '', hyperlink: hyperlinks.hyperlink });
        delete hyperlinks.rId;
      }
      sheet.media.push({
        type: 'image',
        imageId: imageId(resolve(picture.rId, 'image')),
        range,
        hyperlinks,
      });
    }
  }
  if (sheet.background)
    sheet.media.push({
      type: 'background',
      imageId: imageId(target(sheet.background.rId, 'image')),
    });
}

function bindNames(names: PartName[], sheets: Sheet[], budget: Budget) {
  return names.filter(({ name, localSheetId, ranges }) => {
    budget.take('maxDefinedRanges', ranges.length);
    if (name !== '_xlnm.Print_Area' && name !== '_xlnm.Print_Titles') return true;
    const sheet = sheets[localSheetId ?? -1] ?? invalid();
    const setup = (sheet.pageSetup ??= {});
    for (const range of ranges) {
      const ref = range.slice(range.lastIndexOf('!') + 1);
      if (name === '_xlnm.Print_Area') {
        const area = printRange(ref).range;
        setup.printArea = setup.printArea ? setup.printArea + '&&' + area : area;
      } else if (/^\$?\d/.test(ref)) setup.printTitlesRow = titles(ref, true);
      else setup.printTitlesColumn = titles(ref, false);
    }
    return false;
  });
}

const transient = [
  'worksheetHash',
  'worksheetRels',
  'globalRels',
  'sharedStrings',
  'workbookRels',
  'sheetDefs',
  'styles',
  'mediaIndex',
  'drawings',
  'drawingRels',
  'vmlDrawings',
] as const;

/** Resolve part references in detached parser records. Publish only after all
 * sheets validate. Never follow an external target or open a file. */
export function reconcile(model: XlsxReconcileModel, options?: XlsxReadOptions): void {
  const budget = new Budget(options);
  budget.checkpoint();
  const { styles, sharedStrings, ...records } = model;
  const draft: XlsxReconcileModel = structuredClone(records);
  if (styles) draft.styles = styles;
  if (sharedStrings) draft.sharedStrings = sharedStrings;
  const target = relationships(draft.workbookRels, budget);
  const ids = new Set<number>(),
    names = new Set<string>();
  const sheets: Sheet[] = [];
  const paths = new Set<string>();
  for (const [index, medium] of (draft.media ?? []).entries()) {
    budget.take('maxImages');
    medium.index = index;
  }
  for (const table of Object.values(draft.tables ?? {})) {
    budget.take('maxTables');
    for (const col of table.columns) differential(draft, col);
  }
  for (const tab of draft.sheets ?? []) {
    budget.take('maxWorksheets');
    loadedSheetName(tab.name);
    const name = tab.name.toLowerCase();
    const path = resolveTarget('xl/workbook.xml', target(tab.rId, 'worksheet'));
    if (
      paths.has(path) ||
      !Number.isInteger(tab.id) ||
      tab.id < 1 ||
      tab.id > 0xffffffff ||
      ids.has(tab.id) ||
      names.has(name)
    )
      invalid('PACKAGE');
    paths.add(path);
    ids.add(tab.id);
    names.add(name);
    const sheet = lookup(draft.worksheetHash, path);
    sheet.name = tab.name;
    sheet.id = tab.id;
    sheet.state = tab.state;
    sheetRecords(sheet, draft, budget);
    sheets.push(sheet);
  }
  if (!sheets.length) invalid('PACKAGE');
  draft.worksheets = sheets;
  draft.definedNames = bindNames(draft.definedNames ?? [], sheets, budget);
  budget.checkpoint();
  model.worksheets = draft.worksheets;
  model.definedNames = draft.definedNames;
  if (draft.tables) model.tables = draft.tables;
  if (draft.media) model.media = draft.media;
  if (draft.comments) model.comments = draft.comments;
  for (const key of transient) delete model[key];
}
