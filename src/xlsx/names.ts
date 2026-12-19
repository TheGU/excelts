import type { DefinedNames } from '../core/defined-names.js';
import type { Budget } from './reader/budget.js';
import { checkRow, columnLabel, columnNumber } from '../core/address.js';
import { Range } from '../core/range.js';
import type { Worksheet } from '../core/worksheet.js';
import type { XmlNode } from './reader/node.js';
import { invalid } from './reader/budget.js';
import { escapeAttribute, escapeText, decodeText } from './xml.js';

function prefix(sheet: Worksheet): string {
  return "'" + sheet.name.replaceAll("'", "''") + "'!";
}

function* locations(sheet: Worksheet, text: string): Generator<string> {
  const prefixes = [prefix(sheet), sheet.name + '!', "'" + sheet.name + "'!"];
  let offset = 0;
  do {
    const matched = prefixes.find((p) => text.startsWith(p, offset));
    if (!matched) invalid('UNSUPPORTED');
    offset += matched.length;
    const comma = text.indexOf(',', offset);
    yield text.slice(offset, comma === -1 ? undefined : comma);
    if (comma === -1) return;
    offset = comma + 1;
  } while (offset <= text.length);
}

export function titles(text: string, rows: boolean): string {
  const match = (
    rows ? /^\$?([1-9]\d{0,6}):\$?([1-9]\d{0,6})$/ : /^\$?([a-z]{1,3}):\$?([a-z]{1,3})$/i
  ).exec(text);
  if (!match) throw new RangeError('Invalid print title range');
  const start = rows ? Number(match[1]) : columnNumber(match[1]!);
  const end = rows ? Number(match[2]) : columnNumber(match[2]!);
  if (rows) {
    checkRow(start);
    checkRow(end);
  }
  if (start > end) throw new RangeError('Reversed print title range');
  return rows ? start + ':' + end : columnLabel(start) + ':' + columnLabel(end);
}

export function namesXml(sheets: readonly Worksheet[], defined: DefinedNames): string {
  const names = defined.model.map(
    ({ name, ranges }) =>
      `<definedName name="${escapeAttribute(name)}">${escapeText(ranges.join(','))}</definedName>`,
  );
  sheets.forEach((sheet, i) => {
    const { printArea, printTitlesColumn, printTitlesRow } = sheet.pageSetup;
    const write = (name: string, refs: string[]) => {
      const value = refs.map((ref) => prefix(sheet) + ref).join(',');
      names.push(
        `<definedName name="_xlnm.${name}" localSheetId="${i}">${escapeText(value)}</definedName>`,
      );
    };
    if (printArea)
      write(
        'Print_Area',
        printArea.split('&&').map((area) => Range.parse(area).$range),
      );
    const repeat: string[] = [];
    if (printTitlesColumn) repeat.push('$' + titles(printTitlesColumn, false).replace(':', ':$'));
    if (printTitlesRow) repeat.push('$' + titles(printTitlesRow, true).replace(':', ':$'));
    if (repeat.length) write('Print_Titles', repeat);
  });
  return names.length ? '<definedNames>' + names.join('') + '</definedNames>' : '';
}

// Split unions outside quoted sheet names. A doubled apostrophe is a literal.
export function* references(text: string): Generator<string> {
  let start = 0,
    quoted = false;
  for (let i = 0; i < text.length; i++) {
    if (text[i] === "'") {
      if (quoted && text[i + 1] === "'") {
        i++;
        continue;
      }
      quoted = !quoted;
    } else if (text[i] === ',' && !quoted) {
      yield text.slice(start, i).trim();
      start = i + 1;
    }
  }
  if (quoted) invalid();
  yield text.slice(start).trim();
}

export function readNames(
  container: XmlNode,
  sheets: readonly Worksheet[],
  defined: DefinedNames,
  budget: Budget,
): void {
  const areas = new Map<Worksheet, string[]>();
  for (const node of container.children) {
    if (node.uri !== container.uri || node.name !== 'definedName') invalid('PACKAGE');
    const { name, localSheetId } = node.attrs;
    if (!name) invalid();
    if (localSheetId === undefined) {
      for (const ref of references(decodeText(node.text))) {
        budget.take('maxDefinedRanges');
        budget.checkpoint();
        if (!ref.includes('!')) invalid('UNSUPPORTED');
        defined.importRange(ref, decodeText(name));
      }
      continue;
    }
    if (!/^\d+$/.test(localSheetId)) invalid('UNSUPPORTED');
    const sheet = sheets[Number(localSheetId)] ?? invalid();
    for (const ref of locations(sheet, decodeText(node.text))) {
      budget.take('maxDefinedRanges');
      budget.checkpoint();
      switch (name) {
        case '_xlnm._FilterDatabase':
          // openpyxl records the filter range a second time as a hidden local name.
          if (!budget.ignores('autoFilter') && Range.parse(ref).shortRange !== sheet.autoFilter)
            invalid();
          break;
        case '_xlnm.Print_Area': {
          const list = areas.get(sheet) ?? [];
          list.push(Range.parse(ref).range);
          areas.set(sheet, list);
          break;
        }
        case '_xlnm.Print_Titles':
          if (/^\$?\d/.test(ref)) sheet.pageSetup.printTitlesRow = titles(ref, true);
          else sheet.pageSetup.printTitlesColumn = titles(ref, false);
          break;
        default:
          invalid('UNSUPPORTED');
      }
    }
  }
  for (const [sheet, ranges] of areas) sheet.pageSetup.printArea = ranges.join('&&');
}
