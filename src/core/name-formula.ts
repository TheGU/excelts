import { checkRow, columnNumber } from './address.js';
import { Range } from './range.js';
import { tableName } from './table.js';

// A selector contains one field, or a sequence of bracketed fields.
// Commas and colons have meaning only between fields. Escaped brackets
// belong to the column name and cannot end a field.
function selectorEnd(text: string, start: number): number {
  let index = start + 1;
  const currentRow = text[index] === '@';
  if (currentRow) index++;

  let previousItem: string | undefined;
  function field() {
    const begin = index;
    while (index < text.length) {
      const ch = text[index++]!;
      if (ch === "'") {
        if (!/^[\[\]'#@]$/.test(text[index] ?? '')) return;
        index++;
      } else if (ch === '[' || ch === '@') return;
      else if (ch === ']') {
        const label = text.slice(begin, index - 1).trim();
        if (!label) return;
        if (label.startsWith('#')) {
          const item = label.toLowerCase();
          if (currentRow || !/^#(?:all|data|headers|totals|this row)$/.test(item)) return;
          // Only adjacent header, data and total sections can be combined.
          if (
            previousItem &&
            !(previousItem === '#headers' && item === '#data') &&
            !(previousItem === '#data' && item === '#totals')
          )
            return;
          previousItem = item;
          return 'item';
        }
        return 'column';
      }
    }
    return undefined;
  }

  if (text[index] !== '[') return field() ? index : -1;
  let range = false;
  while (text[index] === '[') {
    index++;
    const kind = field();
    if (!kind || (range && kind !== 'column')) return -1;
    while (text[index] === ' ') index++;
    const separator = text[index++];
    if (separator === ']') return index;
    if (range || separator !== (kind === 'item' ? ',' : ':')) return -1;
    range = separator === ':';
    while (text[index] === ' ') index++;
  }
  return -1;
}

// Defined names have no type tag in XLSX. Recognize an expression only
// after seeing an operation, call or explicit table reference. A lone literal
// or cell reference must still pass through the constant or range reader.
// A deleted cell leaves #REF!. The reader drops such a name.
export function isNameFormula(text: string, lostReferences = false): boolean {
  if (!text || text.length > 8192 || (!text.includes('[') && !/[()+*/^%&=<>-]/.test(text)))
    return false;
  const string = /"(?:[^"]|"")*"/y;
  const number = /(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?/y;
  const qualifier = /(?:'(?:[^'\[\]]|'')+'|[\p{L}\p{N}\p{M}_.\\]+)!/uy;
  const identifier = /[_\\\p{L}][_\\.\p{L}\p{N}\p{M}]*/uy;
  const axis = /(?:\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?[1-9]\d{0,6}:\$?[1-9]\d{0,6})/y;
  const reference =
    /\$?[A-Za-z]{1,3}\$?[1-9]\d{0,6}(?::\$?[A-Za-z]{1,3}\$?[1-9]\d{0,6})?(?![\p{L}\p{N}\p{M}_.\\(\[])/uy;
  const operator = /<>|<=|>=|[+*/^&=<>-]/y;
  let index = 0;
  function take(pattern: RegExp) {
    pattern.lastIndex = index;
    const token = pattern.exec(text)?.[0];
    if (token) index = pattern.lastIndex;
    return token;
  }

  // A stack avoids recursive descent on input from an untrusted workbook.
  // A comma separates arguments only in a function call, never a grouping.
  const calls: boolean[] = [];
  let expression = false;
  let expectValue = true;
  while (index < text.length) {
    const ch = text[index]!;
    if (/\s/.test(ch)) {
      index++;
      continue;
    }
    if (!expectValue) {
      if (ch === ')' && calls.length) {
        calls.pop();
        index++;
      } else if (ch === ',' && calls.at(-1)) {
        index++;
        expectValue = true;
      } else if (ch === '%') {
        expression = true;
        index++;
      } else if (take(operator)) {
        expression = true;
        expectValue = true;
      } else return false;
      continue;
    }

    if (ch === '+' || ch === '-') {
      index++;
      continue;
    }
    if (ch === '(') {
      calls.push(false);
      index++;
      expression = true;
      continue;
    }
    if (ch === '"') {
      if (!take(string)) return false;
    } else {
      const sheet = take(qualifier);
      const whole = take(axis);
      const address = whole ? undefined : take(reference);
      if (whole || address) {
        try {
          if (whole) {
            for (const label of whole.replaceAll('$', '').split(':')) {
              if (/^\d/.test(label)) checkRow(Number(label));
              else columnNumber(label);
            }
          } else Range.parseCorners(address!);
        } catch {
          return false;
        }
      } else if (lostReferences && text.startsWith('#REF!', index)) index += 5;
      else if (sheet) return false;
      else if (!take(number)) {
        const name = take(identifier);
        if (!name) return false;
        if (text[index] === '[') {
          try {
            tableName(name);
          } catch {
            return false;
          }
          index = selectorEnd(text, index);
          if (index < 0) return false;
          expression = true;
        } else if (text[index] === '(') {
          expression = true;
          index++;
          if (text[index] === ')') index++;
          else {
            calls.push(true);
            continue;
          }
        }
      }
    }
    expectValue = false;
  }
  return expression && !expectValue && !calls.length;
}
