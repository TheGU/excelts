import { checkName } from './defined-name.js';
import { Range } from './range.js';
import { checkedSheetName } from './sheet-name.js';

/** Fragments select a cell, a range or a workbook-scoped name. Never resolve a path. */
export function internalLink(location: string): string {
  const target = location.startsWith('#') ? location.slice(1) : location;
  if (target.length > 255 || /[\p{Cc}]/u.test(target))
    throw new RangeError('Invalid internal hyperlink');
  const separator = target.lastIndexOf('!');
  // A name can be registered later, including on a sheet not yet written.
  // Keep A1-like tokens on the grid validation path even if out of bounds.
  if (separator < 0 && !/^[a-z]{1,3}[0-9]+$/i.test(target) && !/[:$]/.test(target)) {
    if (target.includes('\\') || /^(?:[rc]|r\d+c\d+)$/i.test(target))
      throw new RangeError('Invalid internal hyperlink');
    checkName(target);
    return '#' + target;
  }
  if (separator >= 0) {
    const label = target.slice(0, separator);
    if (label.startsWith("'")) {
      if (!/^'(?:[^']|'')+'$/u.test(label)) throw new RangeError('Invalid quoted worksheet name');
      checkedSheetName(label.slice(1, -1).replaceAll("''", "'"));
    } else {
      if (!/^[\p{L}\p{N}\p{M}_.]+$/u.test(label)) throw new RangeError('Quote the worksheet name');
      checkedSheetName(label);
    }
  }
  Range.parse(target.slice(separator + 1));
  return '#' + target;
}
