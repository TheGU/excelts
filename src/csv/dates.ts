import { isExcelDate } from '../core/date.js';

const defaults = ['YYYY-MM-DD[T]HH:mm:ssZ', 'YYYY-MM-DD[T]HH:mm:ss', 'MM-DD-YYYY', 'YYYY-MM-DD'];
const months =
  'January February March April May June July August September October November December'.split(
    ' ',
  );
const days = 'Sunday Monday Tuesday Wednesday Thursday Friday Saturday'.split(' ');
const names = {
  MMMM: months,
  MMM: months.map((name) => name.slice(0, 3)),
  dddd: days,
  ddd: days.map((name) => name.slice(0, 3)),
  dd: days.map((name) => name.slice(0, 2)),
  d: days.map((_, index) => String(index)),
  A: ['AM', 'PM'],
  a: ['am', 'pm'],
};
const numeric = {
  YYYY: 'year',
  YY: 'year',
  M: 'month',
  MM: 'month',
  D: 'day',
  DD: 'day',
  H: 'hour',
  HH: 'hour',
  h: 'hour',
  hh: 'hour',
  m: 'minute',
  mm: 'minute',
  s: 'second',
  ss: 'second',
  SSS: 'ms',
} as const;

type Token = keyof typeof numeric | keyof typeof names | 'Z' | 'ZZ';
function named(token: Token): token is keyof typeof names {
  return Object.hasOwn(names, token);
}

// Match the longest token first. A bracketed literal bypasses tokenization.
const tokens = (Object.keys({ ...numeric, ...names, Z: 0, ZZ: 0 }) as Token[]).sort(
  (a, b) => b.length - a.length,
);
type Segment = { token: Token } | { literal: string; bracketed: boolean };

function* segments(format: string): Generator<Segment> {
  for (let i = 0; i < format.length;) {
    if (format[i] === '[') {
      const end = format.indexOf(']', i + 1);
      if (end < 0) throw new RangeError('Unclosed CSV date literal');
      // Empty brackets are visible in the formatted text.
      yield { literal: format.slice(i + 1, end) || '[]', bracketed: true };
      i = end + 1;
      continue;
    }
    const token = tokens.find((t) => format.startsWith(t, i));
    if (token) {
      yield { token };
      i += token.length;
    } else yield { literal: format[i++]!, bracketed: false };
  }
}

const pad = (n: number, len = 2) => String(n).padStart(len, '0');
export function formatCsvDate(date: Date, format?: string, utc = false): string {
  // Historical local clocks can include seconds that getTimezoneOffset loses.
  // ExcelJS rounds only the displayed zone label to a quarter hour.
  const offset = utc ? 0 : -Math.round(date.getTimezoneOffset() / 15) * 15;
  return render(date, format || (utc ? 'YYYY-MM-DD[T]HH:mm:ss[Z]' : defaults[0]!), utc, offset);
}

function render(date: Date, format: string, utc: boolean, offset: number): string {
  const year = utc ? date.getUTCFullYear() : date.getFullYear();
  const month = utc ? date.getUTCMonth() : date.getMonth();
  const day = utc ? date.getUTCDate() : date.getDate();
  const weekday = utc ? date.getUTCDay() : date.getDay();
  const hour = utc ? date.getUTCHours() : date.getHours();
  const minute = utc ? date.getUTCMinutes() : date.getMinutes();
  const second = utc ? date.getUTCSeconds() : date.getSeconds();
  const zone = (offset < 0 ? '-' : '+') + pad(Math.floor(Math.abs(offset) / 60));
  const zoneMinutes = pad(Math.abs(offset) % 60);
  const values: Record<Token, string> = {
    YYYY: pad(year, 4),
    YY: pad(year % 100),
    M: String(month + 1),
    MM: pad(month + 1),
    MMM: names.MMM[month]!,
    MMMM: months[month]!,
    D: String(day),
    DD: pad(day),
    d: String(weekday),
    dd: names.dd[weekday]!,
    ddd: names.ddd[weekday]!,
    dddd: days[weekday]!,
    H: String(hour),
    HH: pad(hour),
    h: String(hour % 12 || 12),
    hh: pad(hour % 12 || 12),
    m: String(minute),
    mm: pad(minute),
    s: String(second),
    ss: pad(second),
    SSS: pad(date.getUTCMilliseconds(), 3),
    A: hour < 12 ? 'AM' : 'PM',
    a: hour < 12 ? 'am' : 'pm',
    Z: zone + ':' + zoneMinutes,
    ZZ: zone + zoneMinutes,
  };
  let text = '';
  for (const part of segments(format)) text += 'token' in part ? values[part.token] : part.literal;
  return text;
}

function parse(text: string, format: string): Date | undefined {
  const fields: Partial<Record<(typeof numeric)[keyof typeof numeric], number>> = {};
  let position = 0;
  let offset: number | undefined;
  let weekday: number | undefined;
  // ExcelJS verifies weekday labels when it formats the parsed date back to
  // text. Until then their characters can obscure a later month name or PM.
  let weekdayWidth = 0;
  let separators = 0;
  let obscuredPeriod = false;
  let period: number | undefined;
  let twelve = false;
  let repeated = false;
  // A weekday or an unknown letter alone does not start the ExcelJS parser.
  // Bracketed text and separators do, even when all date fields are omitted.
  let recognized = false;
  for (const part of segments(format)) {
    if ('literal' in part) {
      // These letters request fields on input but print as letters on
      // output. Treating them as plain text would turn labels into dates.
      if (!part.bracketed && /[SYQwLl]/.test(part.literal)) return;
      recognized ||= part.bracketed || /[-_:/.,()\sz]/.test(part.literal);
      if (!text.startsWith(part.literal, position)) return;
      if (weekdayWidth) {
        for (const ch of part.literal) separators = /[-_:/,()\s]/.test(ch) ? separators + 1 : 0;
      }
      position += part.literal.length;
      continue;
    }
    const token = part.token;
    recognized ||= !token.startsWith('d');
    if (token === 'Z' || token === 'ZZ') {
      const zone = text.slice(position, position + (token === 'Z' ? 6 : 5));
      const pattern =
        token === 'Z' ? /^[+-](?:[01]\d|2[0-3]):[0-5]\d$/ : /^[+-](?:[01]\d|2[0-3])[0-5]\d$/;
      if (!pattern.test(zone)) return;
      repeated ||= offset !== undefined;
      offset =
        (Number(zone.slice(1, 3)) * 60 + Number(zone.slice(-2))) * (zone[0] === '-' ? -1 : 1);
      position += zone.length;
    } else if (named(token)) {
      const choices = names[token];
      const index = choices.findIndex((value) => text.startsWith(value, position));
      if (index < 0) return;
      position += choices[index]!.length;
      if (token === 'MMM' || token === 'MMMM') {
        if (separators < weekdayWidth) return;
        repeated ||= fields.month !== undefined;
        fields.month = index + 1;
      } else if (token === 'A' || token === 'a') {
        if (period !== undefined && period !== index) return;
        period = index;
        obscuredPeriod = separators < weekdayWidth;
      } else {
        if (weekday !== undefined && weekday !== index) return;
        weekday = index;
        weekdayWidth += choices[index]!.length;
        separators = 0;
      }
    } else {
      const variable = token.length === 1;
      const width = variable && /[0-9]/.test(text[position + 1] ?? '') ? 2 : token.length;
      const digits = text.slice(position, position + width);
      if (
        digits.length !== width ||
        !/^\d+$/.test(digits) ||
        (variable && width === 2 && digits[0] === '0')
      )
        return;
      const value = Number(digits);
      const field = numeric[token];
      repeated ||= fields[field] !== undefined;
      fields[field] = token === 'YY' ? value + (value > 68 ? 1900 : 2000) : value;
      if (field === 'hour') twelve = token === 'hh' || token === 'h';
      position += width;
    }
  }
  if (!recognized || position !== text.length) return;
  let { hour = 0 } = fields;
  if (twelve && (hour < 1 || hour > 12)) return;
  if (period !== undefined) {
    if (twelve && period === 1 && obscuredPeriod) return;
    if (twelve) hour = (hour % 12) + 12 * period;
    else if (Number(hour >= 12) !== period) return;
  }
  // Leading omissions use today's local calendar. Once a year or month
  // is supplied, smaller missing components start at the first month or day.
  if (fields.year === undefined) {
    const today = new Date();
    fields.year = today.getFullYear();
    if (fields.month === undefined) {
      fields.month = today.getMonth() + 1;
      fields.day ??= today.getDate();
    }
  }
  const { year, month = 1, day = 1, minute = 0, second = 0, ms = 0 } = fields;
  const check = new Date(Date.UTC(year, month - 1, day, hour, minute, second, ms));
  if (
    year < 1900 ||
    check.getUTCFullYear() !== year ||
    check.getUTCMonth() !== month - 1 ||
    check.getUTCDate() !== day ||
    hour > 23 ||
    minute > 59 ||
    second > 59 ||
    (weekday !== undefined && check.getUTCDay() !== weekday)
  )
    return;
  // A later field can overwrite an earlier one. Compare the original wall clock
  // before applying any offset, including when two tokens use different widths.
  if (repeated && render(check, format, true, offset ?? 0) !== text) return;
  if (offset !== undefined) return new Date(check.getTime() - offset * 60000);
  const local = new Date(year, month - 1, day, hour, minute, second, ms);
  // A wall clock time skipped by a daylight saving change is not a valid match.
  if (local.getHours() !== hour || local.getMinutes() !== minute || local.getDate() !== day) return;
  return local;
}

export function parseCsvDate(
  text: string,
  formats: readonly string[] = defaults,
): Date | undefined {
  if (formats === defaults && ![10, 19, 25].includes(text.length)) return;
  for (const format of formats) {
    const date = parse(text, format);
    if (date && isExcelDate(date)) return date;
  }
  return undefined;
}
