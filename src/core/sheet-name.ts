import { MAX_COLUMNS, MAX_ROWS } from './address.js';

export function sheetNameOrDefault(name: string | undefined, id: number): string {
  return name === undefined ? `sheet${id}` : name;
}

// Messages and truncation follow the ExcelJS name setter. Names that Excel
// could not store or would repair stay invalid.
export function assignedSheetName(name: string): string {
  if (name === 'History')
    throw new RangeError('The name "History" is protected. Please use a different name.');
  checkSheetName(name);
  if (name.length <= 31) return name;
  console.warn(`Worksheet name ${name} exceeds 31 chars. This will be truncated`);
  let short = name.slice(0, 31);
  if (!short.isWellFormed()) short = short.slice(0, -1);
  checkQuotes(short);
  return short;
}

function checkSheetName(name: string): void {
  if (typeof name !== 'string') throw new RangeError('The name has to be a string.');
  if (name === '') throw new RangeError("The name can't be empty.");
  if (/[*?:/\\[\]]/.test(name))
    throw new RangeError(
      `Worksheet name ${name} cannot include any of the following characters: * ? : \\ / [ ]`,
    );
  if (!name.isWellFormed() || /[\p{Cc}\uFFFE\uFFFF]/u.test(name))
    throw new RangeError('Worksheet name cannot include control characters or unpaired surrogates');
  checkQuotes(name);
}

function checkQuotes(name: string): void {
  if (name.startsWith("'") || name.endsWith("'"))
    throw new RangeError(
      `The first or last character of worksheet name cannot be a single quotation mark: ${name}`,
    );
}

/** References to a sheet are never truncated. */
export function checkedSheetName(name: string): string {
  if (typeof name === 'string' && name.length > 31) throw new RangeError('Invalid worksheet name');
  return loadedSheetName(name);
}

/** A name from a file or a model. Other applications write History and names
 * over 31 characters, which must still open. */
export function loadedSheetName(name: string): string {
  checkSheetName(name);
  return name.length <= 31 ? name : cut(name, 31);
}

function cut(name: string, length: number): string {
  let short = name.slice(0, length);
  if (!short.isWellFormed()) short = short.slice(0, -1);
  return short.replace(/'+$/, '');
}

/** Shorten over-long names. A shortened name makes way for every other name.
 * Two equal names that need no cut stay equal for the caller to refuse. */
export function loadedSheetNames(names: readonly string[]): string[] {
  const result = names.map(loadedSheetName);
  const long = (i: number) => result[i] !== names[i];
  const used = new Set(result.filter((_, i) => !long(i)).map((name) => name.toLowerCase()));
  for (const [i, name] of result.entries()) {
    if (!long(i)) continue;
    let next = name;
    for (let n = 2; used.has(next.toLowerCase()); n++)
      next = cut(names[i]!, 31 - String(n).length - 1) + '_' + n;
    used.add(next.toLowerCase());
    result[i] = next;
  }
  return result;
}

// XlsxWriter quote_sheetname: a name that reads as a number or as the start of
// an A1 or R1C1 reference does not resolve without quotes. Quoting is always valid.
function looksLikeReference(name: string): boolean {
  const upper = name.toUpperCase();
  const row = (text: string | undefined) => Number(text) >= 1 && Number(text) <= MAX_ROWS;
  const column = (value: number) => value >= 1 && value <= MAX_COLUMNS;
  const a1 = /^([A-Z]{1,3})(\d+)$/.exec(upper);
  if (
    a1 &&
    column([...a1[1]!].reduce((n, letter) => n * 26 + letter.charCodeAt(0) - 64, 0)) &&
    row(a1[2])
  )
    return true;
  const r1 = /^R(\d+)/.exec(upper);
  if (r1 && row(r1[1])) return true;
  const c1 = /^R?C(\d+)/.exec(upper);
  return (c1 !== null && column(Number(c1[1]))) || upper === 'R' || upper === 'C' || upper === 'RC';
}

/** The sheet part of a reference. `plain` names the characters that may stay bare. */
export function quotedSheetName(name: string, plain: RegExp): string {
  if (plain.test(name) && !/^\d/.test(name) && !looksLikeReference(name)) return name;
  return "'" + name.replaceAll("'", "''") + "'";
}
