import {
  localDefinedNames,
  localNameValues,
  type DefinedNameValues,
  type DefinedNameFormula,
  type DefinedNameConstant,
  restoreLocalNames,
  type DefinedNames,
  type LocalDefinedName,
} from '../core/defined-names.js';
import { isNameFormula } from '../core/name-formula.js';
import { checkText } from '../core/value.js';
import type { Budget } from './reader/budget.js';
import { checkRow, columnLabel, columnNumber, MAX_COLUMNS, MAX_ROWS } from '../core/address.js';
import { Range } from '../core/range.js';
import type { Worksheet } from '../core/worksheet.js';
import { readFlag, type XmlNode } from './reader/node.js';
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

function axisBounds(text: string, rows: boolean): [number, number] {
  const match = (
    rows ? /^\$?([1-9]\d{0,6}):\$?([1-9]\d{0,6})$/ : /^\$?([a-z]{1,3}):\$?([a-z]{1,3})$/i
  ).exec(text);
  if (!match) throw new RangeError('Invalid print row or column range');
  const start = rows ? Number(match[1]) : columnNumber(match[1]!);
  const end = rows ? Number(match[2]) : columnNumber(match[2]!);
  if (rows) {
    checkRow(start);
    checkRow(end);
  }
  if (start > end) throw new RangeError('Reversed print row or column range');
  return [start, end];
}

export function titles(text: string, rows: boolean): string {
  const [start, end] = axisBounds(text, rows);
  return rows ? start + ':' + end : columnLabel(start) + ':' + columnLabel(end);
}

// ExcelJS writes whole axes in compact form, but its own reader expects
// endpoints with both coordinates. Resolve only the bounds, never the cells.
export function printRange(text: string): Range {
  if (/^\$?\d/.test(text)) {
    const [top, bottom] = axisBounds(text, true);
    return new Range(top, 1, bottom, MAX_COLUMNS);
  }
  if (/^\$?[a-z]{1,3}:/i.test(text)) {
    const [left, right] = axisBounds(text, false);
    return new Range(1, left, MAX_ROWS, right);
  }
  return Range.parse(text);
}

function nameXml(
  record: LocalDefinedName | DefinedNameConstant | DefinedNameFormula,
  index?: number,
): string {
  const { name, hidden, comment } = record;
  const scope = index === undefined ? '' : ` localSheetId="${index}"`;
  const visibility = hidden === undefined ? '' : ` hidden="${Number(hidden)}"`;
  const note = comment === undefined ? '' : ` comment="${escapeAttribute(comment)}"`;
  let text: string;
  if ('ranges' in record) text = record.ranges.join(',');
  else if ('formula' in record) text = record.formula;
  else if (typeof record.value === 'string') text = '"' + record.value.replaceAll('"', '""') + '"';
  else if (typeof record.value === 'boolean') text = record.value ? 'TRUE' : 'FALSE';
  else text = Object.is(record.value, -0) ? '-0' : String(record.value);
  return `<definedName name="${escapeAttribute(name)}"${scope}${visibility}${note}>${escapeText(text)}</definedName>`;
}

export function namesXml(sheets: readonly Worksheet[], defined: DefinedNames): string {
  const names: string[] = [];
  function appendValues(values: DefinedNameValues, index?: number) {
    for (const record of values.definedNameConstants ?? []) names.push(nameXml(record, index));
    for (const record of values.definedNameFormulas ?? []) names.push(nameXml(record, index));
  }
  sheets.forEach((sheet, i) => {
    for (const record of localDefinedNames(sheet) ?? []) names.push(nameXml(record, i));
    appendValues(localNameValues(sheet), i);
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
        printArea.split('&&').map((area) => printRange(area).$range),
      );
    const repeat: string[] = [];
    if (printTitlesColumn) repeat.push('$' + titles(printTitlesColumn, false).replace(':', ':$'));
    if (printTitlesRow) repeat.push('$' + titles(printTitlesRow, true).replace(':', ':$'));
    if (repeat.length) write('Print_Titles', repeat);
  });
  // ExcelJS conflates scopes and keeps the last same-named record.
  // Emit globals last so they still resolve correctly for that reader.
  for (const record of defined.model) names.push(nameXml(record));
  appendValues(defined.values);
  return names.length ? '<definedNames>' + names.join('') + '</definedNames>' : '';
}

// The part reader also uses this scanner for raw names. Sheet names use
// apostrophes and text literals use double quotes. Both escape by doubling.
export function* references(text: string): Generator<string> {
  let start = 0;
  let quote: string | undefined;
  for (let i = 0; i < text.length; i++) {
    const char = text[i];
    if (quote !== undefined) {
      if (char !== quote) continue;
      if (text[i + 1] === quote) i++;
      else quote = undefined;
    } else if (char === "'" || char === '"') quote = char;
    else if (char === ',') {
      yield text.slice(start, i).trim();
      start = i + 1;
    }
  }
  if (quote !== undefined) invalid();
  yield text.slice(start).trim();
}

// Recognize only complete scalar literals. Quoted text can contain commas,
// apostrophes and exclamation marks that would otherwise look like references.
function constantValue(text: string): DefinedNameConstant['value'] | undefined {
  if (text.startsWith('"')) {
    if (text.length < 2 || !text.endsWith('"') || text.length > 2 * 32767 + 2) invalid();
    const body = text.slice(1, -1);
    if (body.replaceAll('""', '').includes('"')) invalid('UNSUPPORTED');
    return body.replaceAll('""', '"');
  }
  if (/^(true|false)$/i.test(text)) return text.toUpperCase() === 'TRUE';
  if (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(text)) return undefined;
  const value = Number(text);
  if (!Number.isFinite(value)) invalid();
  // Avoid silently converting a nonzero significand to zero on underflow.
  if (value === 0 && /[1-9]/.test(text.split(/[eE]/, 1)[0]!)) invalid();
  return value;
}

function attributes(node: XmlNode) {
  if (
    node.children.length ||
    Object.keys(node.attrs).some(
      (key) => !['name', 'localSheetId', 'hidden', 'comment'].includes(key),
    )
  )
    invalid('UNSUPPORTED');
  return nameAttributes(node.attrs);
}

export function nameAttributes({ hidden, comment }: XmlNode['attrs']) {
  const note = comment === undefined ? undefined : decodeText(comment);
  if (note !== undefined) {
    try {
      checkText(note);
    } catch {
      invalid();
    }
  }
  return {
    ...(hidden !== undefined && { hidden: readFlag(hidden) }),
    ...(note !== undefined && { comment: note }),
  };
}

export function readNames(
  container: XmlNode,
  targets: ReadonlyMap<number, Worksheet>,
  defined: DefinedNames,
  budget: Budget,
): void {
  const sheets = [...targets.values()];
  const areas = new Map<Worksheet, string[]>();
  const globals: DefinedNameValues = {};
  const locals = new Map<Worksheet, DefinedNameValues & { ranges: LocalDefinedName[] }>();
  for (const node of container.children) {
    if (node.uri !== container.uri || node.name !== 'definedName') invalid('PACKAGE');
    const { localSheetId } = node.attrs;
    if (!node.attrs.name) invalid();
    const name = decodeText(node.attrs.name);
    const text = decodeText(node.text);
    let sheet: Worksheet | undefined;
    if (localSheetId !== undefined) {
      if (!/^\d+$/.test(localSheetId)) invalid('UNSUPPORTED');
      sheet = sheets[Number(localSheetId)] ?? invalid();
    }
    if (!/^_xlnm\./i.test(name)) {
      const scope = sheet ? (locals.get(sheet) ?? { ranges: [] }) : undefined;
      if (sheet && scope) locals.set(sheet, scope);
      const values: DefinedNameValues = scope ?? globals;
      if (isNameFormula(text)) {
        budget.take('maxDefinedRanges');
        budget.checkpoint();
        (values.definedNameFormulas ??= []).push({ name, formula: text, ...attributes(node) });
        continue;
      }
      const value = constantValue(text.trim());
      if (value !== undefined) {
        budget.take('maxDefinedRanges');
        budget.checkpoint();
        (values.definedNameConstants ??= []).push({ name, value, ...attributes(node) });
        continue;
      }
      const ranges: string[] = [];
      for (const ref of references(text)) {
        budget.take('maxDefinedRanges');
        budget.checkpoint();
        if (!ref.includes('!')) invalid('UNSUPPORTED');
        ranges.push(ref);
      }
      const record = { name, ranges, ...attributes(node) };
      if (scope) scope.ranges.push(record);
      else defined.importRanges(record, () => budget.checkpoint());
      continue;
    }
    if (!sheet) invalid('UNSUPPORTED');
    for (const ref of locations(sheet, text)) {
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
          list.push(printRange(ref).range);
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
  defined.restoreValues(globals, () => budget.checkpoint());
  for (const [sheet, scope] of locals)
    restoreLocalNames(sheet, scope.ranges, scope, targets, () => budget.checkpoint());
  for (const [sheet, ranges] of areas) sheet.pageSetup.printArea = ranges.join('&&');
}
