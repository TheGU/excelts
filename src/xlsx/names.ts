import {
  localDefinedNames,
  localNameValues,
  type DefinedNameValues,
  type DefinedNameFormula,
  type DefinedNameConstant,
  restoreLocalNames,
  DefinedNames,
  type LocalDefinedName,
} from '../core/defined-names.js';
import { isNameFormula } from '../core/name-formula.js';
import { storedFormula } from './functions.js';
import type { Budget } from './reader/budget.js';
import { axisBounds, columnLabel, MAX_COLUMNS, MAX_ROWS } from '../core/address.js';
import { Range } from '../core/range.js';
import type { PageSetup } from '../core/page-setup.js';
import type { Worksheet } from '../core/worksheet.js';
import { children, type XmlNode } from './reader/node.js';
import { invalid, optional } from './reader/budget.js';
import { escapeAttribute, escapeText, decodeText } from './xml.js';

function prefix(name: string): string {
  return "'" + name.replaceAll("'", "''") + "'!";
}

function* locations(sheet: Worksheet, text: string): Generator<string> {
  const prefixes = [prefix(sheet.name), sheet.name + '!', "'" + sheet.name + "'!"];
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
  const bounds = axisBounds(text);
  if (!bounds || bounds.rows !== rows) throw new RangeError('Invalid print title range');
  const { start, end } = bounds;
  return rows ? start + ':' + end : columnLabel(start) + ':' + columnLabel(end);
}

// ExcelJS accepts either axis in either field and reads each back by its axis.
// Excel repeats one range per axis. Refuse a second one instead of dropping either.
function titleRanges(...fields: (string | undefined)[]): string[] {
  const ranges = new Map<boolean, string>();
  for (const text of fields) {
    if (!text) continue;
    const rows = axisBounds(text)?.rows ?? false;
    const range = '$' + titles(text, rows).replace(':', ':$');
    if (ranges.has(rows) && ranges.get(rows) !== range)
      throw new RangeError('Only one print title range per axis');
    ranges.set(rows, range);
  }
  // Columns precede rows, as in files saved by Excel.
  return [...ranges].sort(([a], [b]) => Number(a) - Number(b)).map(([, range]) => range);
}

// ExcelJS writes whole axes in compact form, but its own reader expects
// endpoints with both coordinates. Resolve only the bounds, never the cells.
export function printRange(text: string): Range {
  const bounds = axisBounds(text);
  if (!bounds) return Range.parseCorners(text);
  const { start, end, rows } = bounds;
  return rows ? new Range(start, 1, end, MAX_COLUMNS) : new Range(1, start, MAX_ROWS, end);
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
  else if ('formula' in record) text = storedFormula(record.formula);
  else if (typeof record.value === 'string') text = '"' + record.value.replaceAll('"', '""') + '"';
  else if (typeof record.value === 'boolean') text = record.value ? 'TRUE' : 'FALSE';
  else text = Object.is(record.value, -0) ? '-0' : String(record.value);
  return `<definedName name="${escapeAttribute(name)}"${scope}${visibility}${note}>${escapeText(text)}</definedName>`;
}

/** The filter ranges are those the worksheet parts were written with. */
export function namesXml(
  sheets: readonly Worksheet[],
  defined: DefinedNames,
  filters: ReadonlyMap<Worksheet, string>,
): string {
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
      const value = refs.map((ref) => prefix(sheet.name) + ref).join(',');
      names.push(
        `<definedName name="_xlnm.${name}" localSheetId="${i}">${escapeText(value)}</definedName>`,
      );
    };
    if (printArea)
      write(
        'Print_Area',
        printArea.split('&&').map((area) => printRange(area).$range),
      );
    const repeat = titleRanges(printTitlesColumn, printTitlesRow);
    if (repeat.length) write('Print_Titles', repeat);
  });
  // ExcelJS conflates scopes and keeps the last same-named record.
  // Emit globals last so they still resolve correctly for that reader.
  for (const record of defined.writableModel) names.push(nameXml(record));
  appendValues(defined.values);
  // LibreOffice shows the buttons of a filter only with this name, as Excel writes it.
  // ExcelJS lists it as a name of its cells, so it follows the names of the caller.
  sheets.forEach((sheet, i) => {
    const filter = filters.get(sheet);
    if (filter === undefined) return;
    const range = prefix(sheet.name) + Range.parse(filter).$range;
    names.push(
      `<definedName name="_xlnm._FilterDatabase" localSheetId="${i}" hidden="1">${escapeText(range)}</definedName>`,
    );
  });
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

export function nameAttributes({ hidden, comment }: XmlNode['attrs']) {
  const note = comment === undefined ? undefined : decodeText(comment);
  return {
    ...(hidden !== undefined && { hidden: hidden === '1' || hidden === 'true' }),
    ...(note !== undefined && { comment: note }),
  };
}

type PrintSettings = Pick<PageSetup, 'printArea' | 'printTitlesColumn' | 'printTitlesRow'>;
function printSettings(name: string, sheet: Worksheet, text: string, budget: Budget) {
  const settings: PrintSettings = {};
  const refs: string[] = [];
  for (const ref of locations(sheet, text)) {
    budget.take('maxDefinedRanges');
    budget.checkpoint();
    refs.push(ref);
  }
  if (name === '_xlnm.Print_Area')
    settings.printArea = refs.map((ref) => printRange(ref).range).join('&&');
  if (name === '_xlnm.Print_Titles')
    for (const ref of refs)
      if (/^\$?\d/.test(ref)) settings.printTitlesRow = titles(ref, true);
      else settings.printTitlesColumn = titles(ref, false);
  return settings;
}

interface Scope {
  ranges: Map<string, LocalDefinedName>;
  constants: Map<string, DefinedNameConstant>;
  formulas: Map<string, DefinedNameFormula>;
}

/** Positions follow the workbook tabs, including sheets the reader skipped. */
export function readNames(
  container: XmlNode,
  positions: readonly (Worksheet | undefined)[],
  targets: ReadonlyMap<number, Worksheet>,
  defined: DefinedNames,
  budget: Budget,
  renamed: ReadonlyMap<string, string> = new Map(),
): void {
  // Ranges follow a sheet that was renamed on load. Formulas keep their text.
  const prefixes = [...renamed].flatMap(([from, to]) => {
    const next = prefix(to);
    return [prefix(from), from + '!'].map((old) => [old, next] as const);
  });
  const requalify = (ref: string) => {
    const match = prefixes.find(([old]) => ref.startsWith(old));
    return match ? match[1] + ref.slice(match[0].length) : ref;
  };
  const checkpoint = () => budget.checkpoint();
  const scopes = new Map<Worksheet | undefined, Scope>();
  function readName(node: XmlNode) {
    const { localSheetId } = node.attrs;
    const name = decodeText(node.attrs.name ?? invalid());
    const text = decodeText(node.text);
    const sheet =
      localSheetId === undefined ? undefined : (positions[Number(localSheetId)] ?? invalid());
    if (/^_xlnm\./i.test(name)) {
      // Other built-in names repeat a setting of the sheet or belong to a feature
      // the model does not have.
      if (!sheet) return;
      const local = renamed.size ? Array.from(references(text), requalify).join(',') : text;
      const settings = printSettings(name, sheet, local, budget);
      const { printArea } = sheet.pageSetup;
      // ExcelJS writes one record for each print area.
      if (printArea && settings.printArea)
        settings.printArea = printArea + '&&' + settings.printArea;
      Object.assign(sheet.pageSetup, settings);
      return;
    }
    const scope = scopes.get(sheet) ?? {
      ranges: new Map(),
      constants: new Map(),
      formulas: new Map(),
    };
    scopes.set(sheet, scope);
    if (scope.constants.has(name) || scope.formulas.has(name)) invalid();
    // Check each record on its own before it joins the others in its scope.
    const probe = new DefinedNames(targets);
    const attributes = nameAttributes(node.attrs);
    const formula = isNameFormula(text);
    const value = formula ? undefined : constantValue(text.trim());
    if (formula || value !== undefined) {
      budget.take('maxDefinedRanges');
      budget.checkpoint();
      if (scope.ranges.has(name)) invalid();
      if (formula) {
        const record = { name, formula: text, ...attributes };
        probe.restoreValues({ definedNameFormulas: [record] });
        scope.formulas.set(name, record);
      } else {
        const record = { name, value: value!, ...attributes };
        probe.restoreValues({ definedNameConstants: [record] });
        scope.constants.set(name, record);
      }
      return;
    }
    const ranges: string[] = [];
    for (const ref of references(text)) {
      budget.take('maxDefinedRanges');
      budget.checkpoint();
      ranges.push(requalify(ref));
    }
    const record = { name, ranges, ...attributes };
    if (!sheet) defined.importRanges(record, checkpoint);
    else {
      if (scope.ranges.has(name)) invalid();
      probe.importRanges(record, checkpoint);
    }
    scope.ranges.set(name, record);
  }
  for (const node of children(container, 'definedName')) optional(() => readName(node));
  for (const [sheet, { ranges, constants, formulas }] of scopes) {
    const values = {
      definedNameConstants: [...constants.values()],
      definedNameFormulas: [...formulas.values()],
    };
    if (sheet) restoreLocalNames(sheet, [...ranges.values()], values, targets, checkpoint);
    else defined.restoreValues(values, checkpoint);
  }
}
