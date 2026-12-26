import { MAX_COLUMNS, MAX_ROWS } from './address.js';
import { checkContent, richValue, type RichText, type Editable } from './value.js';

export type CommentEditAs = 'absolute' | 'oneCells' | 'twoCells';
interface MarginInput<N = number> {
  readonly insetmode: 'auto' | 'custom';
  readonly inset: readonly N[];
}
export type CommentMargins = Editable<MarginInput>;
export interface CommentProtection {
  locked: 'True' | 'False';
  lockText: 'True' | 'False';
}

// A caller can supply readonly arrays. Imported notes and the public getter
// expose editable runs, colors, margins and protection flags.
interface CommentInput<N = number> {
  texts?: readonly RichText[];
  margins?: Partial<MarginInput<N>>;
  protection?: Partial<CommentProtection>;
  editAs?: CommentEditAs;
  /** Fit the box to the text. An explicit `anchor` takes precedence. */
  autoSize?: boolean;
  /** Explicit note rectangle, given as two column, offset, row, offset groups. */
  anchor?: string;
}
export type Comment = Editable<CommentInput>;
export type CellNote = string | Comment;
export type NoteInput = string | CommentInput;
// ExcelJS declares Number[] on CommentMargins. Only the assignment boundary
// accepts wrappers. All model and file snapshots contain primitive numbers.
export type NoteAssignment = string | CommentInput<Number>;

// Keep the public comma-separated form, but serialize only validated numbers.
// Offsets are local to their cells. Allow wide cells and tall rows without
// imposing default font or pixel dimensions on an imported drawing.
const anchorLimits = [MAX_COLUMNS, 65_536, MAX_ROWS, 65_536];
function checkedAnchor(value: string): string {
  const invalid = () => {
    throw new RangeError('Invalid note anchor');
  };
  if (typeof value !== 'string') return invalid();
  const fields = value.split(',', 9);
  if (fields.length !== 8) return invalid();
  const numbers = fields.map((field, index) => {
    const token = field.trim();
    if (!/^\d+$/.test(token)) return invalid();
    const number = Number(token);
    if (number >= anchorLimits[index % 4]!) return invalid();
    return number;
  });
  for (const i of [0, 2]) {
    const start = numbers[i]!,
      end = numbers[i + 4]!;
    if (start > end || (start === end && numbers[i + 1]! >= numbers[i + 5]!)) return invalid();
  }
  return numbers.join(', ');
}

/** The numbers of a valid anchor. */
export function anchorNumbers(anchor: string): number[] {
  return checkedAnchor(anchor).split(',').map(Number);
}
export function isAnchor(text: string): boolean {
  try {
    return checkedAnchor(text) === text;
  } catch {
    return false;
  }
}

function marginNumber(input: unknown): number {
  if (typeof input === 'number') return input;
  try {
    // Accept branded Number objects from other realms without running
    // caller-supplied conversion hooks.
    return Number.prototype.valueOf.call(input);
  } catch {
    throw new RangeError('Invalid note margins');
  }
}

const anchorModes: readonly string[] = ['absolute', 'oneCells', 'twoCells'];

export function copyNote(note: NoteAssignment, mode: 'snapshot' | 'live' = 'snapshot'): NoteInput {
  if (typeof note === 'string') {
    checkContent(note);
    return note;
  }
  if (!note || typeof note !== 'object' || Array.isArray(note))
    throw new RangeError('Invalid note');
  const { texts, margins, protection, anchor } = note;
  const autoSize = note.autoSize ?? undefined;
  if (autoSize !== undefined && typeof autoSize !== 'boolean')
    throw new TypeError('Expected autoSize to be a boolean');
  // ExcelJS neither moves nor sizes a note with any other anchor token.
  let editAs = note.editAs ?? undefined;
  if (typeof editAs === 'string' && !anchorModes.includes(editAs)) editAs = 'twoCells';
  for (const setting of [margins, protection]) {
    if (
      setting !== undefined &&
      (!setting || typeof setting !== 'object' || Array.isArray(setting))
    )
      throw new RangeError('Invalid note settings');
  }
  if (editAs !== undefined && !anchorModes.includes(editAs))
    throw new RangeError('Invalid note anchor mode');
  // Capture each field before validation so getters cannot change what goes
  // into the VML part between validation and serialization.
  const { insetmode, inset } = margins ?? {};
  if (insetmode !== undefined && insetmode !== 'auto' && insetmode !== 'custom')
    throw new RangeError('Invalid note margin mode');
  let values: readonly number[] | undefined;
  let boxed = false;
  if (inset !== undefined) {
    if (!Array.isArray(inset) || inset.length !== 4) throw new RangeError('Invalid note margins');
    const captured = [inset[0], inset[1], inset[2], inset[3]];
    boxed = captured.some((value) => typeof value !== 'number');
    values = Object.freeze(boxed ? captured.map(marginNumber) : captured);
    if (values.some((n) => !Number.isFinite(n) || n < 0 || n > 1e4))
      throw new RangeError('Invalid note margins');
  }
  const { locked, lockText } = protection ?? {};
  for (const flag of [locked, lockText])
    if (flag !== undefined && flag !== 'True' && flag !== 'False')
      throw new RangeError('Invalid note protection');
  const snapshot = Object.freeze({
    // A note with no runs is distinct from a single empty string run.
    texts: richValue(texts === undefined ? [] : texts).richText,
    ...(margins && {
      margins: Object.freeze({ ...(insetmode && { insetmode }), ...(values && { inset: values }) }),
    }),
    ...(protection && {
      protection: Object.freeze({ ...(locked && { locked }), ...(lockText && { lockText }) }),
    }),
    ...(editAs && { editAs }),
    ...(autoSize !== undefined && { autoSize }),
    ...(anchor !== undefined && { anchor: checkedAnchor(anchor) }),
  });
  if (mode === 'snapshot') return snapshot;
  // Ordinary assignments stay live. Detach a boxed input to keep the
  // editable getter numeric without modifying caller-owned arrays.
  return boxed ? structuredClone(snapshot) : (note as NoteInput);
}
