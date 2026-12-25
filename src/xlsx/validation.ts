import { columnLabel, MAX_COLUMNS, MAX_ROWS, parseAddress } from '../core/address.js';
import {
  type DataValidation,
  type DataValidations,
  ValidationCopies,
  validationFlags,
  validationText,
} from '../core/validation.js';
import { dateSerial, fromSerial } from './date.js';
import { escapeAttribute, escapeText, decodeText } from './xml.js';
import { child, children, type XmlNode } from './reader/node.js';
import { type Budget, invalid } from './reader/budget.js';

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

type ValidationEntry = [string, DataValidation | undefined];

// Only group single-cell assignments. A region can already cover an entire
// sheet, and a removed entry must keep its own empty record.
function validationRanges(rules: DataValidations): ValidationEntry[] {
  const pending = new Map<string, DataValidation>();
  const ranges: ValidationEntry[] = [];
  const cells = [];
  for (const [ref, rule] of Object.entries(rules.snapshot())) {
    if (ref.includes(':') || rule === undefined) ranges.push([ref, rule]);
    else {
      pending.set(ref, rule);
      cells.push({ ref, ...parseAddress(ref) });
    }
  }

  // Numeric column order keeps Z before AA and row 9 before 10. Consume
  // matches as we go so a later rectangle cannot overlap a previous one.
  cells.sort((a, b) => a.col - b.col || a.row - b.row);
  for (const { ref, row, col } of cells) {
    const rule = pending.get(ref);
    if (!rule) continue;
    const left = columnLabel(col);
    let bottom = row;
    while (bottom < MAX_ROWS && sameRule(rule, pending.get(left + (bottom + 1)))) bottom++;
    let right = col;
    columns: while (right < MAX_COLUMNS) {
      const next = columnLabel(right + 1);
      for (let r = row; r <= bottom; r++) if (!sameRule(rule, pending.get(next + r))) break columns;
      right++;
    }
    if (right === col && bottom === row) {
      ranges.push([ref, rule]);
      continue;
    }
    for (let c = col; c <= right; c++) {
      const label = columnLabel(c);
      for (let r = row; r <= bottom; r++) pending.delete(label + r);
    }
    ranges.push([`${ref}:${columnLabel(right)}${bottom}`, rule]);
  }
  return ranges;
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
    const values = rule.formulae.map((value, i) => {
      const text = value instanceof Date ? String(dateSerial(value, date1904)) : String(value);
      return `<formula${i + 1}>${escapeText(text)}</formula${i + 1}>`;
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

export function readValidations(
  node: XmlNode,
  rules: DataValidations,
  date1904: boolean,
  budget: Budget,
): void {
  // All areas of one element share its rule. A new element always starts
  // with a fresh record, even if its text and formulas are identical.
  const copies = new ValidationCopies();
  for (const entry of node.children) {
    if (entry.name !== 'dataValidation' || entry.uri !== node.uri) invalid('UNSUPPORTED');
    const { attrs } = entry;
    const type = (attrs.type ?? 'any') as DataValidation['type'];
    // As in ExcelJS, a rule without formulae also omits its operator.
    const rule = { type } as DataValidation;
    if (type === 'any' && !entry.children.length) {
      if (entry.text.trim() || attrs.operator !== undefined) invalid();
    } else if (entry.children.length) {
      const first = child(entry, 'formula1') ?? invalid('UNSUPPORTED');
      const second = child(entry, 'formula2');
      if (children(entry, 'formula1').length !== 1 || entry.children.length !== (second ? 2 : 1))
        invalid();
      const formulae = [formula(type, first.text, date1904)];
      if (second) formulae.push(formula(type, second.text, date1904));
      rule.formulae = formulae;
      if (type !== 'any' && type !== 'list' && type !== 'custom') rule.operator = 'between';
      if (type !== 'any' && attrs.operator !== undefined)
        rule.operator = attrs.operator as NonNullable<DataValidation['operator']>;
    }
    for (const key of validationFlags) {
      const value = attrs[key];
      if (value === undefined) continue;
      if (!['0', '1', 'true', 'false'].includes(value)) invalid();
      rule[key] = value === '1' || value === 'true';
    }
    for (const key of validationText)
      if (attrs[key] !== undefined) rule[key] = decodeText(attrs[key]);
    // The inverse of the export mapping, so a blocking alert reads back unchanged.
    if (rule.errorStyle === 'stop') rule.errorStyle = 'error';
    const refs = attrs.sqref?.trim() ?? invalid();
    if (!refs) invalid();
    for (const [ref] of refs.matchAll(/\S+/g)) {
      budget.checkpoint();
      budget.take('maxValidationRanges');
      rules.importRange(ref, rule, copies);
    }
  }
}
