import { looseFlag } from './loose.js';
import { Range } from './range.js';
import { moveArea, type GridSplice } from './splice.js';

/** The error checks that a spreadsheet application can skip, in schema order. */
export const ignoredErrorFlags = [
  'evalError',
  'twoDigitTextYear',
  'numberStoredAsText',
  'formula',
  'formulaRange',
  'unlockedFormula',
  'emptyCellReference',
  'listDataValidation',
  'calculatedColumn',
] as const;
type IgnoredErrorFlag = (typeof ignoredErrorFlags)[number];

/** Cells whose green error marks a spreadsheet application hides. At least one flag is on. */
export interface IgnoredError extends Partial<Record<IgnoredErrorFlag, boolean>> {
  /** One range, or several separated by spaces. */
  ref: string;
}

export function ignoredAreas(ref: string): Range[] {
  if (typeof ref !== 'string') throw new TypeError('Expected an ignored error range');
  return ref
    .trim()
    .split(/\s+/)
    .map((area) => Range.parseCorners(area));
}

/** The records after an edit of rows or columns. */
export function moveIgnoredErrors(records: readonly IgnoredError[], lines: GridSplice) {
  return records.flatMap((record) => {
    const areas = record.ref.trim().split(/\s+/);
    const ref = areas.flatMap((area) => moveArea(area, lines) ?? []).join(' ');
    return ref ? [{ ...record, ref }] : [];
  });
}

/** A checked copy of a record. */
export function checkedIgnoredError(input: IgnoredError): IgnoredError {
  if (typeof input !== 'object' || input === null)
    throw new TypeError('Expected an ignored error record');
  const { ref } = input;
  ignoredAreas(ref);
  const result: IgnoredError = { ref };
  let on = false;
  for (const key of ignoredErrorFlags) {
    const value = looseFlag(input[key]);
    if (value === undefined) continue;
    if (typeof value !== 'boolean') throw new TypeError('Invalid ignored error flag');
    result[key] = value;
    on ||= value;
  }
  if (!on) throw new RangeError('Expected an ignored error flag');
  return result;
}
