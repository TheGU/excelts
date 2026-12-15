const defaults = ['YYYY-MM-DD[T]HH:mm:ssZ', 'YYYY-MM-DD[T]HH:mm:ss', 'MM-DD-YYYY', 'YYYY-MM-DD'];
const tokens = ['YYYY', 'SSS', 'MM', 'DD', 'HH', 'mm', 'ss', 'Z'] as const;
type Token = (typeof tokens)[number];
type Segment = { token: Token } | { literal: string };

function* segments(format: string): Generator<Segment> {
  for (let i = 0; i < format.length;) {
    if (format[i] === '[') {
      const end = format.indexOf(']', i + 1);
      if (end < 0) throw new RangeError('Unclosed CSV date literal');
      yield { literal: format.slice(i + 1, end) };
      i = end + 1;
      continue;
    }
    const token = tokens.find((t) => format.startsWith(t, i));
    if (token) {
      yield { token };
      i += token.length;
    } else yield { literal: format[i++]! };
  }
}

const pad = (n: number, len = 2) => String(n).padStart(len, '0');
export function formatCsvDate(date: Date, format?: string, utc = false): string {
  const offset = utc ? 0 : -date.getTimezoneOffset();
  const clock = new Date(date.getTime() + offset * 60000);
  const values: Record<Token, string> = {
    YYYY: pad(clock.getUTCFullYear(), 4),
    MM: pad(clock.getUTCMonth() + 1),
    DD: pad(clock.getUTCDate()),
    HH: pad(clock.getUTCHours()),
    mm: pad(clock.getUTCMinutes()),
    ss: pad(clock.getUTCSeconds()),
    SSS: pad(clock.getUTCMilliseconds(), 3),
    Z:
      (offset < 0 ? '-' : '+') +
      pad(Math.floor(Math.abs(offset) / 60)) +
      ':' +
      pad(Math.abs(offset) % 60),
  };
  let text = '';
  for (const part of segments(format ?? (utc ? 'YYYY-MM-DD[T]HH:mm:ss[Z]' : defaults[0]!)))
    text += 'token' in part ? values[part.token] : part.literal;
  return text;
}

function parse(text: string, format: string): Date | undefined {
  const fields = { YYYY: 1970, MM: 1, DD: 1, HH: 0, mm: 0, ss: 0, SSS: 0 };
  let position = 0,
    offset: number | undefined;
  for (const part of segments(format)) {
    if ('literal' in part) {
      if (!text.startsWith(part.literal, position)) return;
      position += part.literal.length;
    } else if (part.token === 'Z') {
      const zone = text.slice(position, position + 6);
      if (!/^[+-](?:[01]\d|2[0-3]):[0-5]\d$/.test(zone)) return;
      offset = (Number(zone.slice(1, 3)) * 60 + Number(zone.slice(4))) * (zone[0] === '-' ? -1 : 1);
      position += 6;
    } else {
      const digits = text.slice(position, position + part.token.length);
      if (digits.length !== part.token.length || !/^\d+$/.test(digits)) return;
      fields[part.token] = Number(digits);
      position += digits.length;
    }
  }
  if (position !== text.length) return;
  const { YYYY, MM, DD, HH, mm, ss, SSS } = fields;
  const check = new Date(Date.UTC(YYYY, MM - 1, DD, HH, mm, ss, SSS));
  if (
    YYYY < 1900 ||
    check.getUTCFullYear() !== YYYY ||
    check.getUTCMonth() !== MM - 1 ||
    check.getUTCDate() !== DD ||
    HH > 23 ||
    mm > 59 ||
    ss > 59
  )
    return;
  return offset === undefined
    ? new Date(YYYY, MM - 1, DD, HH, mm, ss, SSS)
    : new Date(check.getTime() - offset * 60000);
}

export function parseCsvDate(
  text: string,
  formats: readonly string[] = defaults,
): Date | undefined {
  if (formats === defaults && ![10, 19, 25].includes(text.length)) return;
  for (const format of formats) {
    const date = parse(text, format);
    if (date) return date;
  }
  return undefined;
}
