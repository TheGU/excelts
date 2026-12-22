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
