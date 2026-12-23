import { parseAddress } from './address.js';
import type { Cell } from './cell.js';
import { ValueType } from './enums.js';
import { copyNote, type Comment, type CellNote, type NoteInput } from './note.js';
import {
  copyStyle,
  defaultStyle,
  isLocaleFormat,
  retainedFormatId,
  type CellStyle,
} from './style.js';
import {
  checkText,
  snapshotValue,
  valueType,
  type Editable,
  type StoredCellValue,
  type FormulaResult,
} from './value.js';

/** A built-in format with no fixed spelling is carried only on detached models. */
export type ModelStyle = CellStyle & { numFmtId?: number };

// Each capture or restore gets its own map. Immutable defaults may share
// storage without sharing any public mutations. On restore use the first
// cell to create an editor only when a second cell needs the same style.
export type CapturedStyles = WeakMap<object, Editable<ModelStyle>>;
export type RestoredStyles = WeakMap<ModelStyle, Cell>;

export interface CellModel {
  address: string;
  style: Editable<ModelStyle>;
  type: ValueType;
  value?: Editable<StoredCellValue>;
  text?: string;
  hyperlink?: string;
  tooltip?: string;
  master?: string;
  directMerge?: 'shared' | 'independent';
  formula?: string;
  sharedFormula?: string;
  result?: Editable<FormulaResult>;
  shareType?: 'shared' | 'array';
  ref?: string;
  date1904?: boolean;
  comment?: { type: 'note'; note: Comment; author?: string };
}

export interface RowModel {
  cells: CellModel[];
  number: number;
  min: number;
  max: number;
  height?: number | undefined;
  style: Editable<ModelStyle>;
  hidden: boolean;
  outlineLevel: number;
  collapsed: boolean;
}

export function styleModel(style: CellStyle): Editable<ModelStyle> {
  const model: Editable<ModelStyle> = structuredClone(
    Object.fromEntries(Object.entries(style).filter(([, entry]) => entry !== undefined)),
  );
  const id = retainedFormatId(style);
  if (id !== undefined) model.numFmtId = id;
  return model;
}

export function decodeStyleModel(style: ModelStyle = defaultStyle): CellStyle {
  if (!style || typeof style !== 'object' || Array.isArray(style))
    throw new TypeError('Expected a model style object');
  const id = Object.hasOwn(style, 'numFmtId') ? style.numFmtId : undefined;
  if (id !== undefined && !isLocaleFormat(id)) throw new RangeError('Invalid model format ID');
  // A caller-supplied format, including an explicit clear, supersedes the ID.
  return copyStyle(style, Object.hasOwn(style, 'numFmt') ? undefined : id);
}

const defaultInset = [0.13, 0.13, 0.25, 0.25];
function commentModel(note: NoteInput, author: string): NonNullable<CellModel['comment']> {
  const content = typeof note === 'string' ? { texts: [{ text: note }] } : note;
  return {
    type: 'note',
    ...(author !== 'Author' && { author }),
    note: structuredClone({
      texts: content.texts ?? [],
      ...(content.anchor !== undefined && { anchor: content.anchor }),
      margins: { insetmode: 'auto', inset: defaultInset, ...content.margins },
      protection: { locked: 'True', lockText: 'True', ...content.protection },
      editAs: content.editAs ?? 'absolute',
    }) as Comment,
  };
}

export function cellModel(cell: Cell, styles?: CapturedStyles): CellModel {
  const { address, type, noteSnapshot: note } = cell;
  const key = styles && cell.styleIdentity;
  let style = key && styles?.get(key);
  if (!style) {
    style = styleModel(cell.styleSnapshot);
    if (key) styles?.set(key, style);
  }
  const base = {
    address,
    type,
    style,
    ...(note !== undefined && { comment: commentModel(note, cell.noteAuthor) }),
  };
  if (type === ValueType.Merge)
    return {
      ...base,
      master: cell.master.address,
      ...(cell.directMerge && { directMerge: cell.directMerge }),
    };
  const value = cell.valueSnapshot;
  if (value === null) return base;
  if (
    typeof value === 'object' &&
    ('formula' in value || 'sharedFormula' in value || 'hyperlink' in value)
  )
    return { ...base, ...structuredClone(value) };
  return {
    ...base,
    type: type === ValueType.RichText ? ValueType.String : type,
    value: structuredClone(value) as Editable<StoredCellValue>,
  };
}

function decodeValue(model: CellModel): StoredCellValue {
  const {
    type,
    formula,
    sharedFormula,
    result,
    shareType,
    ref,
    date1904,
    hyperlink,
    text,
    tooltip,
  } = model;
  if (type === ValueType.Null) return null;
  if (type === ValueType.Hyperlink) {
    if (text === undefined || hyperlink === undefined)
      throw new TypeError('Incomplete hyperlink model');
    return snapshotValue({ text, hyperlink, ...(tooltip !== undefined && { tooltip }) });
  }
  if (type === ValueType.Formula) {
    const extra = {
      ...(result !== undefined && { result }),
      ...(date1904 !== undefined && { date1904 }),
    };
    if (
      sharedFormula !== undefined &&
      formula === undefined &&
      shareType === undefined &&
      ref === undefined
    )
      return snapshotValue({ sharedFormula, ...extra });
    if (formula === undefined || sharedFormula !== undefined)
      throw new TypeError('Invalid formula model');
    return snapshotValue({
      formula,
      ...extra,
      ...(shareType !== undefined && { shareType }),
      ...(ref !== undefined && { ref }),
    });
  }
  if (model.value === undefined) throw new TypeError('Missing cell model value');
  const value = snapshotValue(model.value);
  const actual = valueType(value);
  if (actual !== type && !(actual === ValueType.RichText && type === ValueType.String))
    throw new TypeError('Cell model type mismatch');
  return value;
}

function decodeNote(comment: NonNullable<CellModel['comment']>): CellNote {
  if (comment.type !== 'note') throw new TypeError('Invalid cell comment type');
  const note = copyNote(comment.note);
  if (typeof note === 'string') return note;
  const { texts, margins, protection, editAs } = note;
  if (
    note.anchor === undefined &&
    texts?.length === 1 &&
    !texts[0]!.font &&
    (!editAs || editAs === 'absolute') &&
    (!margins?.insetmode || margins.insetmode === 'auto') &&
    (!margins?.inset || margins.inset.every((n, i) => n === defaultInset[i])) &&
    protection?.locked !== 'False' &&
    protection?.lockText !== 'False'
  )
    return texts[0]!.text;
  return structuredClone(note) as Comment;
}

export function decodeCell(model: CellModel, styles?: RestoredStyles) {
  parseAddress(model.address);
  const value = decodeValue(model);
  const source = model.style;
  const previous = source && styles?.get(source);
  const style = previous ? previous.styleEditor : decodeStyleModel(source ?? defaultStyle);
  const note = model.comment === undefined ? undefined : decodeNote(model.comment);
  const author = model.comment?.author ?? 'Author';
  checkText(author);
  return { value, style, note, author, source };
}
