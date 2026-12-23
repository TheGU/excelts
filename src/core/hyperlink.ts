import { axisBounds } from './address.js';
import { checkName } from './defined-name.js';
import { Range } from './range.js';
import { checkedSheetName } from './sheet-name.js';

/** Fragments select a cell, a range or a defined name. Never resolve a path. */
export function internalLink(location: string): string {
  const target = location.startsWith('#') ? location.slice(1) : location;
  if (target.length > 255 || /[\p{Cc}]/u.test(target))
    throw new RangeError('Invalid internal hyperlink');
  const separator = target.lastIndexOf('!');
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
  // A link can precede its definition. Validate the suffix independently
  // so a sheet qualifier cannot turn an invalid address into a valid name.
  const destination = target.slice(separator + 1);
  if (/^[a-z]{1,3}[0-9]+$/i.test(destination) || /[:$]/.test(destination)) {
    if (!axisBounds(destination)) Range.parseCorners(destination);
  } else {
    if (destination.includes('\\') || /^(?:[rc]|r\d+c\d+)$/i.test(destination))
      throw new RangeError('Invalid internal hyperlink');
    checkName(destination);
  }
  return '#' + target;
}
