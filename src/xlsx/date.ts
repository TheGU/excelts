import { clockEpoch, millisecondsPerDay as day } from '../core/date.js';

const base1900 = Date.UTC(1899, 11, 31);
const base1904 = Date.UTC(1904, 0, 1);
const january1900 = Date.UTC(1900, 0, 1);
const march1900 = Date.UTC(1900, 2, 1);

export function dateSerial(date: Date, date1904: boolean): number {
  const time = date.getTime();
  if (date1904) return (time - base1904) / day;
  // Clock times and earlier dates count from the clock day, as in ExcelJS.
  if (time < january1900) return (time - clockEpoch) / day;
  // Excel reserves serial 60 for a day that does not exist in the Gregorian calendar.
  return (time - base1900) / day + (time >= march1900 ? 1 : 0);
}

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
