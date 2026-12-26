import { base1900, base1904, clockEpoch, millisecondsPerDay as day } from '../core/date.js';

// Preserve Excel's fictional 1900-02-29 as a number, including fractions of the day.
// Serials beyond the range of a Date also stay numbers.
export function fromSerial(value: number, date1904: boolean): Date | number {
  if (!date1904) {
    // Dates before the clock day. A serial outside the Date range stays numeric.
    if (value < 0) {
      const date = new Date(clockEpoch + Math.round(value * day));
      return Number.isFinite(date.getTime()) ? date : value;
    }
    if (value >= 60 && value < 61) return value;
    if (value < 1) {
      const elapsed = Math.round(value * day);
      return elapsed === day ? value : new Date(clockEpoch + elapsed);
    }
  }
  const date = new Date(
    (date1904 ? base1904 : base1900) +
      Math.round(value * day) -
      (!date1904 && value >= 61 ? day : 0),
  );
  return Number.isFinite(date.getTime()) ? date : value;
}
