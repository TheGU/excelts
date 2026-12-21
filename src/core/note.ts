import { checkText, richValue, type RichText } from './value.js';
export type CommentEditAs = 'absolute' | 'oneCells' | 'twoCells';
export interface CommentMargins {
  readonly insetmode: 'auto' | 'custom';
  readonly inset: readonly number[];
}
export interface CommentProtection {
  readonly locked: 'True' | 'False';
  readonly lockText: 'True' | 'False';
}
export interface Comment {
  texts?: readonly RichText[];
  margins?: Partial<CommentMargins>;
  protection?: Partial<CommentProtection>;
  editAs?: CommentEditAs;
}
export type CellNote = string | Comment;
export function copyNote(note: CellNote): CellNote {
  if (typeof note === 'string') {
    checkText(note);
    return note;
  }
  return copyComment(note);
}

export function withCommentField<K extends keyof Comment>(
  source: Comment,
  key: K,
  value: Comment[K],
): Comment {
  return copyComment({ ...source, [key]: value }, source);
}

function copyComment(note: Comment, previous?: Comment): Comment {
  const { texts, margins, protection, editAs } = note;
  for (const setting of [margins, protection]) {
    if (
      setting !== undefined &&
      (!setting || typeof setting !== 'object' || Array.isArray(setting))
    )
      throw new RangeError('Invalid note settings');
  }
  if (editAs !== undefined && !['absolute', 'oneCells', 'twoCells'].includes(editAs))
    throw new RangeError('Invalid note anchor mode');
  if (margins?.insetmode !== undefined && !['auto', 'custom'].includes(margins.insetmode))
    throw new RangeError('Invalid note margin mode');
  const inset = margins?.inset;
  if (
    inset !== undefined &&
    (!Array.isArray(inset) ||
      inset.length !== 4 ||
      Array.from(inset).some((n) => !Number.isFinite(n) || n < 0 || n > 1e4))
  )
    throw new RangeError('Invalid note margins');
  for (const flag of [protection?.locked, protection?.lockText])
    if (flag !== undefined && flag !== 'True' && flag !== 'False')
      throw new RangeError('Invalid note protection');
  return Object.freeze({
    texts: texts && texts === previous?.texts ? texts : richValue(texts ?? []).richText,
    ...(margins && {
      margins:
        margins === previous?.margins
          ? margins
          : Object.freeze({ ...margins, ...(inset && { inset: Object.freeze([...inset]) }) }),
    }),
    ...(protection && {
      protection:
        protection === previous?.protection ? protection : Object.freeze({ ...protection }),
    }),
    ...(editAs && { editAs }),
  });
}
