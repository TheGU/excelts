import { columnLabel, MAX_COLUMNS, MAX_ROWS } from '../core/address.js';
import {
  type DataValidation,
  type DataValidations,
  type ValidationRecord,
  moveRule,
  ValidationCopies,
  validationFlags,
  validationText,
  errorStyles,
} from '../core/validation.js';
import { dateSerial, fromSerial } from './date.js';
import { escapeAttribute, escapeText, decodeText } from './xml.js';
import { child, children, type XmlNode } from './reader/node.js';
import { type Budget, optional } from './reader/budget.js';
import { storedFormula } from './functions.js';
import { formulaText } from '../core/value.js';
import { Range } from '../core/range.js';
import { translateFormula } from '../core/translate.js';
import { foreign, x14, xm } from './visual-rules.js';

function sameRule(a: DataValidation, b: DataValidation | undefined): boolean {
  if (!b || a.type !== b.type || a.operator !== b.operator) return false;
  for (const key of validationFlags) if (a[key] !== b[key]) return false;
  for (const key of validationText) if (a[key] !== b[key]) return false;
  if (!a.formulae || !b.formulae) return a.formulae === b.formulae;
  if (a.formulae.length !== b.formulae.length) return false;
  for (const [i, value] of a.formulae.entries()) {
    const other = b.formulae[i];
    if (value === other) continue;
    // Comparing enumerable fields alone would treat all dates as equal.
    if (!(value instanceof Date && other instanceof Date && value.getTime() === other.getTime()))
      return false;
  }
  return true;
}

// In a range each cell reads a relative reference from its own position, so
// cells with the same formula text would no longer check the same cells.
function hasRelativeReference({ formulae }: DataValidation): boolean {
  return !!formulae?.some((value) => {
    if (typeof value !== 'string') return false;
    const text = formulaText(value);
    return translateFormula(text, 1, 1) !== translateFormula(text, 0, 0);
  });
}

// Two rules with relative references agree if both count from the same origin.
function sameMeaning(a: ValidationRecord, b: ValidationRecord | undefined, relative: boolean) {
  if (!b || !sameRule(a.rule!, b.rule)) return false;
  if (!relative) return true;
  return !!a.origin && a.origin.row === b.origin?.row && a.origin.col === b.origin.col;
}

type ValidationEntry = [string, DataValidation | undefined];

// Only group single-cell assignments. A region can already cover an entire
// sheet, and a removed entry must keep its own empty record.
function validationRanges(rules: DataValidations): ValidationEntry[] {
  const pending = new Map<string, ValidationRecord>();
  const ranges: ValidationEntry[] = [];
  const cells: ValidationRecord[] = [];
  function write(ref: string, { rule, origin, cell }: ValidationRecord) {
    ranges.push([ref, rule && origin ? moveRule(rule, origin, cell) : rule]);
  }
  for (const record of rules.records()) {
    if (/[: ]/.test(record.ref) || !record.rule) write(record.ref, record);
    else {
      pending.set(record.ref, record);
      cells.push(record);
    }
  }

  // Numeric column order keeps Z before AA and row 9 before 10. Consume
  // matches as we go so a later rectangle cannot overlap a previous one.
  cells.sort(({ cell: a }, { cell: b }) => a.col - b.col || a.row - b.row);
  for (const record of cells) {
    const { ref, origin } = record;
    if (!pending.has(ref)) continue;
    const relative = hasRelativeReference(record.rule!);
    if (relative && !origin) {
      write(ref, record);
      continue;
    }
    const { row, col } = record.cell;
    const left = columnLabel(col);
    let bottom = row;
    while (bottom < MAX_ROWS && sameMeaning(record, pending.get(left + (bottom + 1)), relative))
      bottom++;
    let right = col;
    columns: while (right < MAX_COLUMNS) {
      const next = columnLabel(right + 1);
      for (let r = row; r <= bottom; r++)
        if (!sameMeaning(record, pending.get(next + r), relative)) break columns;
      right++;
    }
    if (right === col && bottom === row) {
      write(ref, record);
      continue;
    }
    for (let c = col; c <= right; c++) {
      const label = columnLabel(c);
      for (let r = row; r <= bottom; r++) pending.delete(label + r);
    }
    write(`${ref}:${columnLabel(right)}${bottom}`, record);
  }
  return ranges;
}

// Dates that went through JSON are text. As a formula, 2020-01-01 is a subtraction.
function isoDate<T>(value: T): T | Date {
  const match =
    typeof value === 'string' &&
    /^(\d{4}-\d\d-\d\d)(?:(T\d\d:\d\d(?::\d\d(?:\.\d+)?)?)(Z|[+-]\d\d:\d\d)?)?$/.exec(value);
  if (!match) return value;
  const [, day = '', time = 'T00:00', zone = 'Z'] = match;
  // A day that does not exist can roll over to the next month.
  const exists = new Date(day + 'T00:00Z').toJSON()?.startsWith(day);
  const date = new Date(day + time + zone);
  return exists && Number.isFinite(date.getTime()) ? date : value;
}

export function validationsXml(rules: DataValidations, date1904: boolean): string {
  const entries = validationRanges(rules);
  if (!entries.length) return '';
  const parts = entries.map(([sqref, rule]) => {
    // ExcelJS serializes a removed address as an unrestricted validation.
    if (rule === undefined) return `<dataValidation sqref="${sqref}"/>`;
    const attrs = [`sqref="${sqref}"`];
    if (rule.type !== 'any') attrs.unshift(`type="${rule.type}"`);
    if (rule.type !== 'any' && rule.operator && rule.operator !== 'between')
      attrs.push(`operator="${rule.operator}"`);
    for (const key of validationFlags)
      if (rule[key] !== undefined) attrs.push(`${key}="${rule[key] ? 1 : 0}"`);
    for (const key of validationText) {
      const value = rule[key];
      if (value === undefined) continue;
      // ExcelJS documents "error" for a blocking alert. OOXML calls it "stop".
      const text = key === 'errorStyle' && value === 'error' ? 'stop' : value;
      attrs.push(`${key}="${escapeAttribute(text)}"`);
    }
    if (!rule.formulae?.length) return `<dataValidation ${attrs.join(' ')}/>`;
    const values = rule.formulae.map((formula, i) => {
      const value = rule.type === 'date' ? isoDate(formula) : formula;
      const text = value instanceof Date ? String(dateSerial(value, date1904)) : String(value);
      return `<formula${i + 1}>${escapeText(storedFormula(formulaText(text)))}</formula${i + 1}>`;
    });
    return `<dataValidation ${attrs.join(' ')}>${values.join('')}</dataValidation>`;
  });
  return `<dataValidations count="${entries.length}">${parts.join('')}</dataValidations>`;
}

function formula(
  type: DataValidation['type'],
  text: string,
  date1904: boolean,
): number | Date | string {
  if (
    type === 'any' ||
    type === 'list' ||
    type === 'custom' ||
    // ExcelJS preserves time limits as formula text, even for fractions of a day.
    type === 'time' ||
    !/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(text)
  )
    return decodeText(text);
  const value = Number(text);
  return type === 'date' ? fromSerial(value, date1904) : value;
}

function readRule(node: XmlNode, date1904: boolean): DataValidation {
  const { attrs } = node;
  const type = attrs.type === undefined || attrs.type === 'none' ? 'any' : attrs.type;
  const rule = { type } as DataValidation;
  const formulae = ['formula1', 'formula2'].flatMap((key) => {
    const operand = child(node, key);
    return operand ? [formula(rule.type, operand.text, date1904)] : [];
  });
  // As in ExcelJS, a rule without formulae also omits its operator. A list
  // still gets an empty array, which its type requires.
  if (formulae.length) {
    rule.formulae = formulae;
    if (type !== 'any' && type !== 'list' && type !== 'custom') rule.operator = 'between';
    if (type !== 'any' && attrs.operator !== undefined)
      rule.operator = attrs.operator as NonNullable<DataValidation['operator']>;
  } else if (rule.type === 'list') rule.formulae = [];
  for (const key of validationFlags) {
    const value = attrs[key];
    if (value !== undefined) rule[key] = value === '1' || value === 'true';
  }
  for (const key of validationText)
    if (attrs[key] !== undefined) rule[key] = decodeText(attrs[key]);
  // Keep the rest of a rule whose alert style no application knows.
  if (rule.errorStyle !== undefined && !errorStyles.includes(rule.errorStyle))
    delete rule.errorStyle;
  return rule;
}

/** The rules of the extension block, in the form of the ordinary element. */
export function extendedValidations(list: XmlNode | undefined): XmlNode[] {
  return (list ? children(list, 'ext') : []).flatMap((ext) => {
    const block = foreign(ext, x14, 'dataValidations');
    if (!block) return [];
    const entries = children(block, 'dataValidation').map((entry) => ({
      ...entry,
      attrs: { ...entry.attrs, sqref: foreign(entry, xm, 'sqref')?.text ?? '' },
      children: entry.children.map((item) => ({
        ...item,
        text: foreign(item, xm, 'f')?.text ?? item.text,
      })),
    }));
    return [{ ...block, children: entries }];
  });
}

export function readValidations(
  node: XmlNode,
  rules: DataValidations,
  date1904: boolean,
  budget: Budget,
): void {
  // All areas of one element share its rule. A new element always starts
  // with a fresh record, even if its text and formulas are identical.
  const copies = new ValidationCopies();
  for (const entry of children(node, 'dataValidation')) {
    const rule = optional(() => readRule(entry, date1904));
    if (!rule) continue;
    const ranges: Range[] = [];
    for (const [ref] of (entry.attrs.sqref ?? '').matchAll(/\S+/g)) {
      budget.checkpoint();
      budget.take('maxValidationRanges');
      const range = optional(() => Range.parseCorners(ref));
      if (range) ranges.push(range);
    }
    optional(() =>
      rules.loadRanges(ranges, rule, copies, (pieces) => {
        budget.checkpoint();
        budget.take('maxValidationRanges', pieces);
      }),
    );
  }
}
