import {
  type DataValidation,
  type DataValidations,
  validationFlags,
  validationText,
} from '../core/validation.js';
import { dateSerial, fromSerial } from './date.js';
import { escapeAttribute, escapeText, decodeText } from './xml.js';
import { child, children, type XmlNode } from './reader/node.js';
import { type Budget, invalid } from './reader/budget.js';

export function validationsXml(rules: DataValidations, date1904: boolean): string {
  const entries = Object.entries(rules.snapshot());
  if (!entries.length) return '';
  const parts = entries.map(([sqref, rule]) => {
    // ExcelJS serializes a removed address as an unrestricted validation.
    if (rule === undefined) return `<dataValidation sqref="${sqref}"/>`;
    const attrs = [`sqref="${sqref}"`];
    if (rule.type !== 'any') attrs.unshift(`type="${rule.type}"`);
    if (rule.operator && rule.operator !== 'between') attrs.push(`operator="${rule.operator}"`);
    for (const key of validationFlags)
      if (rule[key] !== undefined) attrs.push(`${key}="${rule[key] ? 1 : 0}"`);
    for (const key of validationText) {
      const value = rule[key];
      if (value === undefined) continue;
      // ExcelJS documents "error" for a blocking alert. OOXML calls it "stop".
      const text = key === 'errorStyle' && value === 'error' ? 'stop' : value;
      attrs.push(`${key}="${escapeAttribute(text)}"`);
    }
    if (rule.type === 'any') return `<dataValidation ${attrs.join(' ')}/>`;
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
    type === 'list' ||
    type === 'custom' ||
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
  for (const entry of node.children) {
    if (entry.name !== 'dataValidation' || entry.uri !== node.uri) invalid('UNSUPPORTED');
    const { attrs } = entry;
    const type = (attrs.type ?? 'any') as DataValidation['type'];
    let rule: DataValidation;
    if (type === 'any') {
      if (entry.children.length || entry.text.trim() || attrs.operator !== undefined) invalid();
      rule = { type };
    } else {
      const first = child(entry, 'formula1') ?? invalid('UNSUPPORTED');
      const second = child(entry, 'formula2');
      if (children(entry, 'formula1').length !== 1 || entry.children.length !== (second ? 2 : 1))
        invalid();
      const formulae = [formula(type, first.text, date1904)];
      if (second) formulae.push(formula(type, second.text, date1904));
      rule = { type, formulae };
      if (attrs.operator !== undefined)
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
    const refs = attrs.sqref?.trim() ?? invalid();
    if (!refs) invalid();
    for (const [ref] of refs.matchAll(/\S+/g)) {
      budget.checkpoint();
      budget.take('maxValidationRanges');
      rules.importRange(ref, rule);
    }
  }
}
