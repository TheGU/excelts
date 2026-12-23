import { MAX_COLUMNS, MAX_ROWS } from './address.js';
import { checkText, richValue, type RichText, type Editable } from './value.js';

export type CommentEditAs = 'absolute' | 'oneCells' | 'twoCells';
interface MarginInput {
  readonly insetmode: 'auto' | 'custom';
  readonly inset: readonly number[];
}
export type CommentMargins = Editable<MarginInput>;
export interface CommentProtection {
  locked: 'True' | 'False';
  lockText: 'True' | 'False';
}

// A caller can supply readonly arrays. Imported notes and the public getter
// expose editable runs, colors, margins and protection flags.
interface CommentInput {
  texts?: readonly RichText[];
  margins?: Partial<MarginInput>;
  protection?: Partial<CommentProtection>;
  editAs?: CommentEditAs;
  /** Explicit note rectangle, given as two column, offset, row, offset groups. */
  anchor?: string;
}
export type Comment = Editable<CommentInput>;
export type CellNote = string | Comment;
export type NoteInput = string | CommentInput;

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

export function copyNote(note: NoteInput): NoteInput {
  if (typeof note === 'string') {
    checkText(note);
    return note;
  }
  if (!note || typeof note !== 'object' || Array.isArray(note))
    throw new RangeError('Invalid note');
  const { texts, margins, protection, editAs, anchor } = note;
  for (const setting of [margins, protection]) {
    if (
      setting !== undefined &&
      (!setting || typeof setting !== 'object' || Array.isArray(setting))
    )
      throw new RangeError('Invalid note settings');
  }
  if (editAs !== undefined && !['absolute', 'oneCells', 'twoCells'].includes(editAs))
    throw new RangeError('Invalid note anchor mode');
  // Capture each field before validation so getters cannot change what goes
  // into the VML part between validation and serialization.
  const { insetmode, inset } = margins ?? {};
  if (insetmode !== undefined && insetmode !== 'auto' && insetmode !== 'custom')
    throw new RangeError('Invalid note margin mode');
  let values: readonly number[] | undefined;
  if (inset !== undefined) {
    if (!Array.isArray(inset) || inset.length !== 4) throw new RangeError('Invalid note margins');
    values = Object.freeze([inset[0], inset[1], inset[2], inset[3]]);
    if (values.some((n) => !Number.isFinite(n) || n < 0 || n > 1e4))
      throw new RangeError('Invalid note margins');
  }
  const { locked, lockText } = protection ?? {};
  for (const flag of [locked, lockText])
    if (flag !== undefined && flag !== 'True' && flag !== 'False')
      throw new RangeError('Invalid note protection');
  return Object.freeze({
    // A note with no runs is distinct from a single empty string run.
    texts:
      texts === undefined || (Array.isArray(texts) && !texts.length)
        ? Object.freeze([])
        : richValue(texts).richText,
    ...(margins && {
      margins: Object.freeze({ ...(insetmode && { insetmode }), ...(values && { inset: values }) }),
    }),
    ...(protection && {
      protection: Object.freeze({ ...(locked && { locked }), ...(lockText && { lockText }) }),
    }),
    ...(editAs && { editAs }),
    ...(anchor !== undefined && { anchor: checkedAnchor(anchor) }),
  });
}
