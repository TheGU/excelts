import { ValidationCopies } from './validation.js';
import type { KeptCopies } from './preserved-model.js';
import { addressCoordinates, parseAddress, type Address } from './address.js';
import { Range, type Location } from './range.js';
import type { Axis } from './axis.js';
import type { Cell } from './cell.js';
import { StyleEditor, styleFields, type EditableStyle } from './field-editor.js';
import { ValueType } from './enums.js';
import {
  copyNote,
  type Comment,
  type CellNote,
  type NoteInput,
  type NoteAssignment,
} from './note.js';
import {
  borderSides,
  checkedFont,
  checkedColor,
  type Font,
  copyStyle,
  StyleCopies,
  StylePatch,
  styleKeys,
  type Color,
  type BorderDiagonal,
  type GradientStop,
  type FillGradientPath,
  type FillGradientAngle,
  defaultStyle,
  isLocaleFormat,
  checkedStyleName,
  formatDetails,
  hasDetails,
  type CellStyle,
} from './style.js';
import {
  checkText,
  ModelRichText,
  type ModelValues,
  snapshotValue,
  cellImage,
  JsonValue,
  valueType,
  type Editable,
  type StoredCellValue,
  type HyperlinkLabel,
  type FormulaResult,
} from './value.js';

/** Detached models also carry what a file holds beside the fields of ExcelJS. */
export type ModelStyle = CellStyle & {
  /** A built-in number format with no fixed spelling. */
  numFmtId?: number;
  /** The text was entered with a leading apostrophe. */
  quotePrefix?: boolean;
  /** The name of a cell style of the workbook. */
  cellStyle?: string;
};

// Each capture or restore gets its own map. Immutable defaults may share
// storage without sharing any public mutations. On restore use the first
// owner to create an editor only when another owner needs the same style.
const components = ['font', 'alignment', 'protection', 'border', 'fill'] as const;
type Component = (typeof components)[number];

type ComponentIdentities = Partial<Record<Component, object | undefined>>;
type Gradient = FillGradientPath | FillGradientAngle;
type Center = FillGradientPath['center'];

class EditableGradients {
  readonly arrays = new WeakMap<readonly GradientStop[], Editable<GradientStop>[]>();
  readonly stops = new WeakMap<GradientStop, Editable<GradientStop>>();
  readonly centers = new WeakMap<Center, Editable<Center>>();
}

export class ModelContext<T> implements ModelValues {
  readonly styles = new WeakMap<object, T>();
  partialPatches?: WeakMap<object, EditableStyle>;
  /** For the pictures of a model that brings its own images. */
  checkImage?: (id: number) => unknown;
  #validations?: ValidationCopies;
  get validations() {
    return (this.#validations ??= new ValidationCopies());
  }
  get dates() {
    return this.validations.dates;
  }
  #keptParts?: KeptCopies;
  get keptParts() {
    return (this.#keptParts ??= new Map());
  }
  #errors?: ModelValues['errors'];
  get errors() {
    return (this.#errors ??= new WeakMap());
  }
  #rich?: ModelRichText;
  #gradients?: EditableGradients;
  readonly #fonts = new WeakMap<Font, Editable<Font>>();
  readonly copies = new StyleCopies();
  readonly #colors = new WeakMap<Color, Editable<Color>>();
  readonly #edges = new WeakMap<BorderDiagonal, Editable<BorderDiagonal>>();

  // Validation preserves identity in frozen records. Separate structured
  // clones need one editable counterpart per checked color or edge.
  #color(source: Color, copy: Editable<Color>): Editable<Color> {
    const previous = this.#colors.get(source);
    if (previous) return previous;
    this.#colors.set(source, copy);
    return copy;
  }

  modelColor(input: Color): Editable<Color> {
    const source = checkedColor(input, this.copies);
    return this.#color(source, { ...source });
  }

  // A text run can use the same font as a cell or column. Use checked
  // records as keys so either kind of owner can appear first.
  #font(source: Font, copy?: Editable<Font>): Editable<Font> {
    const previous = this.#fonts.get(source);
    if (previous) return previous;
    const font: Editable<Font> = copy ?? structuredClone(source);
    if (source.color && font.color) font.color = this.#color(source.color, font.color);
    this.#fonts.set(source, font);
    return font;
  }

  get richText(): ModelRichText {
    return (this.#rich ??= new ModelRichText((font) => this.#font(checkedFont(font, this.copies))));
  }

  // Copy a shared array only once. Distinct arrays can still have a
  // common stop, and path gradients can share a center independently.
  #gradient(fill: Gradient): Editable<Gradient> {
    const copies = (this.#gradients ??= new EditableGradients());
    let stops = copies.arrays.get(fill.stops);
    if (!stops) {
      stops = fill.stops.map((source) => {
        const previous = copies.stops.get(source);
        if (previous) return previous;
        const stop = {
          position: source.position,
          color: this.#color(source.color, { ...source.color }),
        };
        copies.stops.set(source, stop);
        return stop;
      });
      copies.arrays.set(fill.stops, stops);
    }
    if (fill.gradient === 'angle') return { ...fill, stops };
    let center = copies.centers.get(fill.center);
    if (!center) {
      center = { ...fill.center };
      copies.centers.set(fill.center, center);
    }
    return { ...fill, stops, center };
  }

  editableCopy(source: CellStyle, identities: ComponentIdentities = source): EditableStyle {
    let target: EditableStyle;
    if (identities.fill && source.fill?.type === 'gradient') {
      const { fill, ...rest } = source;
      target = structuredClone(rest);
      target.fill = this.#gradient(fill);
    } else target = structuredClone(source) as EditableStyle;
    // A frozen snapshot can back several independent inherited styles.
    // Only follow links from components with an editable identity.
    if (identities.font && source.font && target.font)
      target.font = this.#font(source.font, target.font);
    const fill = identities.fill && source.fill,
      copy = target.fill;
    if (fill?.type === 'pattern' && copy?.type === 'pattern') {
      if (fill.fgColor && copy.fgColor) copy.fgColor = this.#color(fill.fgColor, copy.fgColor);
      if (fill.bgColor && copy.bgColor) copy.bgColor = this.#color(fill.bgColor, copy.bgColor);
    }
    if (!identities.border || !source.border || !target.border) return target;
    for (const side of borderSides) {
      const edge = source.border[side],
        line = target.border[side];
      if (!edge || !line) continue;
      const previous = this.#edges.get(edge);
      if (previous) target.border[side] = previous;
      else {
        if (edge.color && line.color) line.color = this.#color(edge.color, line.color);
        this.#edges.set(edge, line);
      }
    }
    return target;
  }

  // Keep the fields separate: an empty object can serve as both a font and
  // an alignment, but the two records are validated and edited differently.
  readonly #owners: Partial<Record<Component, WeakMap<object, T>>> = {};
  previous(key: Component, source: object, owner: T): T | undefined {
    const entries = (this.#owners[key] ??= new WeakMap<object, T>());
    const previous = entries.get(source);
    if (!previous) entries.set(source, owner);
    return previous;
  }
}
export type CaptureContext = ModelContext<Editable<ModelStyle>>;
type StyleOwner = Cell | Axis;
type StyleHandle = { readonly styleEditor: StyleEditor };
export type RestoreContext = ModelContext<StyleHandle>;

export interface CellModel {
  address: string;
  style: Editable<ModelStyle>;
  type: ValueType;
  value?: Editable<StoredCellValue>;
  text?: Editable<HyperlinkLabel>;
  hyperlink?: string;
  tooltip?: string;
  master?: string;
  /** The object behind a JSON string, as ExcelJS reports it. */
  rawValue?: object;
  directMerge?: 'shared' | 'independent';
  formula?: string;
  sharedFormula?: string;
  result?: Editable<FormulaResult>;
  shareType?: 'shared' | 'array';
  ref?: string;
  dynamic?: boolean;
  /** ExcelJS writer metadata on a manually linked master without an explicit ref. */
  range?: { model: Location & { sheetName?: undefined } };
  /** Writer-local shared formula index. Reassigned when saving. */
  si?: number;
  date1904?: boolean;
  comment?: { type: 'note'; note: Comment; author?: string };
}

// The upstream declarations use an Address record and a direct comment.
// Live models use an A1 string and a note wrapper. Keep snapshots unambiguous.
export type CellModelInput = Omit<CellModel, 'address' | 'comment' | 'text' | 'value'> & {
  text?: CellModel['text'];
  value?: CellModel['value'];
  address: string | Address;
  comment?: NonNullable<CellModel['comment']> | Exclude<NoteAssignment, string>;
};

export function modelAddress(value: CellModelInput['address']): ReturnType<typeof parseAddress> {
  if (typeof value === 'string') return parseAddress(value);
  if (
    !value ||
    typeof value !== 'object' ||
    Array.isArray(value) ||
    !('address' in value) ||
    !('$col$row' in value)
  )
    throw new RangeError('Invalid cell model address');
  const { row, col } = addressCoordinates(value);
  return { row, col };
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

export function styleModel(
  style: CellStyle,
  context?: CaptureContext | RestoreContext,
  identities?: ComponentIdentities,
): Editable<ModelStyle> {
  const fields = Object.fromEntries(
    Object.entries(style).filter(([, entry]) => entry !== undefined),
  );
  const model: Editable<ModelStyle> = context
    ? context.editableCopy(fields, identities)
    : structuredClone(fields);
  const { numFmtId, quotePrefix, cellStyle } = formatDetails(style);
  if (numFmtId !== undefined) model.numFmtId = numFmtId;
  if (quotePrefix) model.quotePrefix = true;
  if (cellStyle !== undefined) model.cellStyle = cellStyle;
  return model;
}

export function decodeStyleModel(
  style: ModelStyle = defaultStyle,
  fields: CellStyle = style,
  copies?: StyleCopies,
  kind: 'ordinary' | 'differential' = 'ordinary',
): CellStyle {
  if (!style || typeof style !== 'object' || Array.isArray(style))
    throw new TypeError('Expected a model style object');
  const id = Object.hasOwn(style, 'numFmtId') ? style.numFmtId : undefined;
  // ExcelJS writes a workbook-local unsigned ID onto a differential style.
  // Its explicit code can change after export, so never reuse that ID.
  if (id !== undefined && !isLocaleFormat(id)) {
    if (
      kind !== 'differential' ||
      typeof fields.numFmt !== 'string' ||
      fields.numFmt === '' ||
      !Number.isInteger(id) ||
      id < 0 ||
      id > 0xffffffff
    )
      throw new RangeError('Invalid model format ID');
  }
  const { quotePrefix = false, cellStyle } = style;
  if (typeof quotePrefix !== 'boolean') throw new TypeError('Invalid quote prefix');
  // A caller-supplied format, including an explicit clear, supersedes the ID.
  const numFmtId = Object.hasOwn(style, 'numFmt') ? undefined : id;
  if (kind === 'differential') return copyStyle(fields, { numFmtId }, copies);
  return copyStyle(
    fields,
    {
      numFmtId,
      quotePrefix: quotePrefix || undefined,
      cellStyle: cellStyle === undefined ? undefined : checkedStyleName(cellStyle),
    },
    copies,
  );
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
      ...(content.autoSize !== undefined && { autoSize: content.autoSize }),
      margins: { insetmode: 'auto', inset: defaultInset, ...content.margins },
      protection: { locked: 'True', lockText: 'True', ...content.protection },
      editAs: content.editAs ?? 'absolute',
    }) as Comment,
  };
}

export function captureModelStyle(
  target: StyleOwner,
  context: CaptureContext,
): Editable<ModelStyle> {
  if (!target.styleIdentity) return styleModel(target.styleSnapshot);
  return captureEditorStyle(target.styleEditor, context);
}

export function captureEditorStyle(editor: StyleEditor, context: CaptureContext) {
  const key = editor.identity;
  const existing = context.styles.get(key);
  if (existing) return existing;
  const { snapshot, identities } = editor.modelSource(context.copies);
  return captureStyleRecord(key, snapshot, identities, context);
}

function captureStyleRecord(
  key: object | undefined,
  snapshot: CellStyle,
  identities: ComponentIdentities,
  context: CaptureContext,
) {
  // A cell's editable view has hidden accessors for absent fields. Once
  // we know the full style, reuse its patch if no extra values are present.
  const patch = key && context.partialPatches?.get(key);
  if (
    patch &&
    !hasDetails(snapshot) &&
    styleKeys.every((field) => snapshot[field] === undefined || Object.hasOwn(patch, field))
  ) {
    context.styles.set(key, patch);
    return patch;
  }
  const style = styleModel(snapshot, context, identities);
  if (key) context.styles.set(key, style);
  for (const field of components) {
    const source = identities[field];
    if (!source || !style[field]) continue;
    const previous = context.previous(field, source, style);
    if (previous) Reflect.set(style, field, previous[field]);
  }
  return style;
}

// A table patch only writes enumerable fields. Keep explicit clears in
// the editable model even though ordinary cell styles omit undefined.
function retainClears(source: CellStyle, style: EditableStyle) {
  for (const key of styleKeys) {
    if (!Object.hasOwn(style, key) && Object.prototype.propertyIsEnumerable.call(source, key))
      Reflect.set(style, key, undefined);
  }
  return style;
}

export function captureTableStyle(source: CellStyle, context: CaptureContext): EditableStyle {
  // A full cell style can also read inherited and hidden fields. In that
  // case share only the patch's components with the full style.
  const partial = styleKeys.some(
    (key) => key in source && !Object.prototype.propertyIsEnumerable.call(source, key),
  );
  const existing = context.styles.get(source);
  if (
    existing &&
    (!partial ||
      styleKeys.every(
        (field) =>
          existing[field] === undefined ||
          Object.prototype.propertyIsEnumerable.call(source, field),
      ))
  )
    return retainClears(source, existing);
  const patch = new StylePatch(source, context.copies);
  const style = captureStyleRecord(
    partial ? undefined : source,
    patch.snapshot,
    patch.live,
    context,
  );
  if (partial) (context.partialPatches ??= new WeakMap()).set(source, style);
  return retainClears(source, style);
}

export function restoreTableStyle(source: CellStyle, context: RestoreContext): EditableStyle {
  // The model input has already been cloned, so only enumerable fields remain.
  return retainClears(source, restoreLinkedStyle(source, context));
}

// Register linked styles before walking the grid, including their nested components.
export function captureRuleStyle(source: CellStyle, context: CaptureContext): EditableStyle {
  const existing = context.styles.get(source);
  if (existing) return existing;
  const fields = styleFields(source);
  return captureStyleRecord(source, copyStyle(fields, undefined, context.copies), fields, context);
}

export function restoreLinkedStyle(source: ModelStyle, context: RestoreContext): EditableStyle {
  const existing = context.styles.get(source);
  if (existing) return existing.styleEditor.view;
  const fields = styleFields(source);
  const checked = decodeStyleModel(source, fields, context.copies, 'differential');
  const style = styleModel(checked, context, fields);
  const owner = { styleEditor: StyleEditor.fromLive(style) };
  context.styles.set(source, owner);
  for (const key of components) {
    const input = fields[key];
    if (!input || !style[key]) continue;
    const previous = context.previous(key, input, owner);
    if (previous) Reflect.set(style, key, previous.styleEditor.read(key));
  }
  return style;
}

export function cellModel(cell: Cell, context: CaptureContext = new ModelContext()): CellModel {
  const { address, type, noteSnapshot: note } = cell;
  const style = captureModelStyle(cell, context);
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
  const value = cell.captureValue(context);
  if (value === null) return base;
  if (value instanceof JsonValue)
    return { ...base, type: ValueType.String, value: value.text, rawValue: value.raw };
  if (
    typeof value === 'object' &&
    ('formula' in value || 'sharedFormula' in value || 'hyperlink' in value)
  )
    return { ...base, ...value };
  return { ...base, type: type === ValueType.RichText ? ValueType.String : type, value };
}

function decodeValue(
  model: Omit<CellModelInput, 'address'>,
  address: ReturnType<typeof parseAddress>,
  context: RestoreContext,
): StoredCellValue {
  const {
    type,
    formula,
    sharedFormula,
    result,
    shareType,
    ref,
    dynamic,
    date1904,
    hyperlink,
    text,
    tooltip,
  } = model;
  if (type === ValueType.Null) return null;
  const linked = type === ValueType.Hyperlink;
  if (linked && formula === undefined && sharedFormula === undefined) {
    // ExcelJS imports an explicit blank as a record with both slots present.
    // Keep rejecting an incomplete model and never discard a supplied value.
    const label =
      text === undefined &&
      Object.hasOwn(model, 'text') &&
      Object.hasOwn(model, 'value') &&
      model.value === undefined
        ? ''
        : text;
    // A model states a link in full. Only value assignment completes one.
    if (label === undefined || !hyperlink) throw new TypeError('Incomplete hyperlink model');
    return snapshotValue(
      { text: label, hyperlink, ...(tooltip !== undefined && { tooltip }) },
      context,
    );
  }
  if (linked || type === ValueType.Formula) {
    if (linked && !hyperlink) throw new TypeError('Incomplete hyperlink model');
    // The ExcelJS reader moves the cached result of a linked formula to its text.
    const moved = linked && result === undefined && text !== '';
    const cached = moved ? (text as FormulaResult | undefined) : result;
    const extra = {
      ...(cached !== undefined && { result: cached }),
      ...(date1904 !== undefined && { date1904 }),
      ...(linked && { text, hyperlink, tooltip }),
    };
    if (sharedFormula !== undefined && shareType === undefined && ref === undefined)
      return snapshotValue(
        { sharedFormula, ...(formula !== undefined && { formula }), ...extra },
        context,
      );
    if (formula === undefined) throw new TypeError('Invalid formula model');
    if (shareType === 'shared' && ref === undefined) {
      // ExcelJS attaches the last inferred bounds to a manual master during
      // export. Validate them, then let the current links define the next save.
      const bounds = model.range?.model;
      if (!bounds || bounds.sheetName !== undefined)
        throw new RangeError('Expected local shared formula bounds');
      const range = new Range(bounds.top, bounds.left, bounds.bottom, bounds.right);
      if (range.top !== address.row || range.left !== address.col)
        throw new RangeError('Shared formula must start at the top left');
      return snapshotValue(
        { formula, ...(sharedFormula !== undefined && { sharedFormula }), ...extra },
        context,
      );
    }
    if (sharedFormula !== undefined) throw new TypeError('Invalid formula model');
    return snapshotValue(
      {
        formula,
        ...extra,
        ...(shareType !== undefined && { shareType }),
        ...(ref !== undefined && { ref }),
        ...(dynamic !== undefined && { dynamic }),
      },
      context,
    );
  }
  const input = model.value;
  if (input === undefined) throw new TypeError('Missing cell model value');
  const value = snapshotValue(input, context);
  const actual = valueType(value);
  if (actual !== type && !(actual === ValueType.RichText && type === ValueType.String))
    throw new TypeError('Cell model type mismatch');
  return value;
}

function decodeNote(input: NoteAssignment): CellNote {
  const note = copyNote(input);
  if (typeof note === 'string') return note;
  const { texts, margins, protection, editAs } = note;
  if (
    note.anchor === undefined &&
    !note.autoSize &&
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

// A detached merge editor has no cell owner until its first follower is read.
export function restoreEditorStyle(source: ModelStyle, context: RestoreContext): StyleEditor {
  const existing = context.styles.get(source);
  if (existing) return existing.styleEditor;
  const owner = { styleEditor: new StyleEditor(defaultStyle) };
  const restored = restoreModelStyle(owner, source, context);
  owner.styleEditor = restored instanceof StyleEditor ? restored : new StyleEditor(restored);
  return owner.styleEditor;
}

export function restoreModelStyle(
  target: StyleHandle,
  source: ModelStyle,
  context: RestoreContext,
) {
  const previous = context.styles.get(source);
  if (previous) return previous.styleEditor;
  const fields = styleFields(source);
  const snapshot = decodeStyleModel(source, fields, context.copies);
  let live: EditableStyle | undefined;
  for (const key of components) {
    const input = fields[key];
    if (!input || !snapshot[key]) continue;
    const owner = context.previous(key, input, target);
    if (owner) Reflect.set((live ??= {}), key, owner.styleEditor.read(key));
  }
  // Only open components that can contain nested references. Whole
  // component links already point at the first owner's editable record.
  const font = !live?.font && snapshot.font;
  const border = !live?.border && snapshot.border;
  const fill = !live?.fill && snapshot.fill;
  const coloredFill = fill && (fill.type === 'gradient' || fill.fgColor || fill.bgColor);
  if (font || border || coloredFill) {
    const parts = context.editableCopy({
      ...(font && { font }),
      ...(border && { border }),
      ...(coloredFill && { fill }),
    });
    Object.assign((live ??= {}), parts);
  }
  context.styles.set(source, target);
  return live ? new StyleEditor(snapshot, live) : snapshot;
}

export function decodeCell(
  model: Omit<CellModelInput, 'address'>,
  cell: Cell,
  address: ReturnType<typeof parseAddress>,
  context?: RestoreContext,
) {
  context ??= new ModelContext();
  const value = decodeValue(model, address, context);
  const image = cellImage(value);
  if (image)
    (context.checkImage ?? ((id) => cell.worksheet.workbook.checkImage(id)))(image.imageId);
  const source = model.style;
  const style = source
    ? restoreModelStyle(cell, source, context)
    : decodeStyleModel(source ?? defaultStyle);
  const comment = model.comment;
  let note: CellNote | undefined;
  let author = 'Author';
  if (comment !== undefined) {
    if (!comment || typeof comment !== 'object' || Array.isArray(comment))
      throw new TypeError('Invalid cell comment');
    if ('type' in comment) {
      if (comment.type !== 'note') throw new TypeError('Invalid cell comment type');
      note = decodeNote(comment.note);
      author = comment.author ?? author;
      checkText(author);
    } else {
      if ('note' in comment || 'author' in comment)
        throw new TypeError('Missing cell comment type');
      note = decodeNote(comment);
    }
  }
  return { value, style, note, author };
}
