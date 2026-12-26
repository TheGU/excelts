// Dates from another window or a host structuredClone have another prototype.
// Read the native slot without consulting coercion hooks, tags or overridden
// methods. Keep NaN distinct from a non-date so callers can reject invalid dates.
export function dateTime(value: unknown): number | undefined {
  if (
    value === null ||
    typeof value !== 'object' ||
    Array.isArray(value) ||
    Object.getPrototypeOf(value) === Object.prototype
  )
    return undefined;
  try {
    return Date.prototype.getTime.call(value);
  } catch {
    return undefined;
  }
}

export function isDate(value: unknown): value is Date {
  return dateTime(value) !== undefined;
}

// ExcelJS uses this UTC day to represent a clock without a calendar date.
export const clockEpoch = Date.UTC(1899, 11, 30);
export const millisecondsPerDay = 86_400_000;

// The days with the serial number 0 in the two date systems of Excel.
export const base1900 = Date.UTC(1899, 11, 31);
export const base1904 = Date.UTC(1904, 0, 1);
const january1900 = Date.UTC(1900, 0, 1);
const march1900 = Date.UTC(1900, 2, 1);

export function dateSerial(date: Date, date1904: boolean): number {
  const time = date.getTime();
  if (date1904) return (time - base1904) / millisecondsPerDay;
  // Clock times and earlier dates count from the clock day, as in ExcelJS.
  if (time < january1900) return (time - clockEpoch) / millisecondsPerDay;
  // Excel reserves serial 60 for a day that does not exist in the Gregorian calendar.
  return (time - base1900) / millisecondsPerDay + (time >= march1900 ? 1 : 0);
}

export function isExcelDate(date: Date): boolean {
  const year = date.getUTCFullYear();
  return year >= 1900 && year <= 9999;
}
