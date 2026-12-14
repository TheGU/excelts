const day = 86_400_000;
const base1900 = Date.UTC(1899, 11, 31);
const base1904 = Date.UTC(1904, 0, 1);
const march1900 = Date.UTC(1900, 2, 1);

export function dateSerial(date: Date, date1904: boolean): number {
  const time = date.getTime();
  if (date1904) return (time - base1904) / day;
  // Excel reserves serial 60 for a day that does not exist in the Gregorian calendar.
  return (time - base1900) / day + (time >= march1900 ? 1 : 0);
}
