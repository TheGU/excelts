import { checkRow, columnNumber } from './address.js';
import { Range } from './range.js';

// Defined names have no type tag in XLSX. Recognize an expression only
// after seeing an operation or call. A lone literal or reference must still
// pass through the stricter constant or range reader.
export function isNameFormula(text: string): boolean {
  if (!text || text.length > 8192 || !/[()+*/^%&=<>-]/.test(text)) return false;
  const string = /"(?:[^"]|"")*"/y;
  const number = /(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?/y;
  const qualifier = /(?:'(?:[^'\[\]]|'')+'|[\p{L}\p{N}\p{M}_.\\]+)!/uy;
  const identifier = /[_\\\p{L}][_\\.\p{L}\p{N}\p{M}]*/uy;
  const axis = /(?:\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?[1-9]\d{0,6}:\$?[1-9]\d{0,6})/y;
  const reference =
    /\$?[A-Za-z]{1,3}\$?[1-9]\d{0,6}(?::\$?[A-Za-z]{1,3}\$?[1-9]\d{0,6})?(?![\p{L}\p{N}\p{M}_.\\(])/uy;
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
          } else Range.formulaRange(address!);
        } catch {
          return false;
        }
      } else if (sheet) return false;
      else if (!take(number)) {
        if (!take(identifier)) return false;
        if (text[index] === '(') {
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
