import { Range } from '../core/range.js';
import type { Worksheet } from '../core/worksheet.js';
import type { XmlNode } from './reader/node.js';
import { invalid } from './reader/budget.js';

function location(sheet: Worksheet, text: string): string {
  const quoted = "'" + sheet.name.replaceAll("'", "''") + "'!";
  for (const prefix of [quoted, sheet.name + '!', "'" + sheet.name + "'!"]) {
    if (text.startsWith(prefix)) return text.slice(prefix.length);
  }
  return invalid('UNSUPPORTED');
}

// openpyxl records a hidden local name in addition to the worksheet range.
// Only accept the duplicate when the two sources agree.
export function readLocalNames(container: XmlNode, sheets: readonly Worksheet[]): void {
  for (const node of container.children) {
    if (node.uri !== container.uri || node.name !== 'definedName') invalid('PACKAGE');
    const { name, localSheetId } = node.attrs;
    if (localSheetId === undefined || !/^\d+$/.test(localSheetId)) invalid('UNSUPPORTED');
    const sheet = sheets[Number(localSheetId)] ?? invalid();
    if (name === '_xlnm._FilterDatabase') {
      if (Range.parse(location(sheet, node.text)).shortRange !== sheet.autoFilter) invalid();
    } else invalid('UNSUPPORTED');
  }
}
