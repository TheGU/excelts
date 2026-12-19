import { Range } from './range.js';
import { checkedSheetName } from './sheet-name.js';

/** A fragment may only select cells in this workbook. No expressions or file targets. */
export function internalLink(location: string): string {
  const target = location.startsWith('#') ? location.slice(1) : location;
  if (target.length > 100 || /[\p{Cc}]/u.test(target))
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
  Range.parse(target.slice(separator + 1));
  return '#' + target;
}
