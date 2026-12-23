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

export function isClockTime(time: number): boolean {
  return time >= clockEpoch && time < clockEpoch + millisecondsPerDay;
}

export function isExcelDate(date: Date): boolean {
  const year = date.getUTCFullYear();
  return year >= 1900 && year <= 9999;
}
