import { VisualWriter, VisualReader } from './visual-rules.js';
import {
  MAX_RULE_PRIORITY,
  textConditions,
  type ConditionalFormattingOptions,
  type ConditionalFormattingRule,
  type ContainsTextOperators,
  type TimePeriodTypes,
  type CellIsOperators,
} from '../core/conditional-formatting.js';
import type { CellStyle } from '../core/style.js';
import { Range } from '../core/range.js';
import { timeFormula } from './time-period.js';
import { decodeText, escapeText, escapeAttribute } from './xml.js';
import { invalid, type Budget } from './reader/budget.js';
import { child, children, type XmlNode } from './reader/node.js';
import type { Styles } from './styles.js';

function textFormula(operator: ContainsTextOperators, text: string, anchor: string): string {
  switch (operator) {
    case 'containsText':
      return `NOT(ISERROR(SEARCH("${text.replaceAll('"', '""')}",${anchor})))`;
    case 'containsBlanks':
      return `LEN(TRIM(${anchor}))=0`;
    case 'notContainsBlanks':
      return `LEN(TRIM(${anchor}))>0`;
    case 'containsErrors':
      return `ISERROR(${anchor})`;
    case 'notContainsErrors':
      return `NOT(ISERROR(${anchor}))`;
  }
}

function ruleXml(
  rule: ConditionalFormattingRule,
  anchor: string,
  priority: number,
  styles: Styles,
  visual: VisualWriter,
  ref: string,
): string {
  const type = rule.type === 'containsText' ? rule.operator! : rule.type;
  const attrs = [`type="${type}"`, `priority="${priority}"`];
  if (rule.style) attrs.push(`dxfId="${styles.differential(rule.style)}"`);
  if (rule.stopIfTrue) attrs.push('stopIfTrue="1"');
  if (rule.type === 'iconSet' || rule.type === 'dataBar' || rule.type === 'colorScale')
    return visual.rule(rule, ref, attrs);
  let formulae = 'formulae' in rule ? rule.formulae : undefined;
  switch (rule.type) {
    case 'cellIs':
      attrs.push(`operator="${rule.operator}"`);
      break;
    case 'top10':
      attrs.push(`rank="${rule.rank}"`);
      if (rule.bottom) attrs.push('bottom="1"');
      if (rule.percent) attrs.push('percent="1"');
      break;
    case 'aboveAverage':
      attrs.push(`aboveAverage="${Number(rule.aboveAverage)}"`);
      break;
    case 'timePeriod':
      attrs.push(`timePeriod="${rule.timePeriod}"`);
      formulae ??= [timeFormula(rule.timePeriod!, anchor)];
      break;
    case 'containsText':
      if (rule.operator === 'containsText') {
        attrs.push('operator="containsText"');
        if (rule.text !== undefined) attrs.push(`text="${escapeAttribute(rule.text)}"`);
      }
      formulae ??= [textFormula(rule.operator!, rule.text ?? '', anchor)];
      break;
  }
  const body =
    formulae?.map((value) => `<formula>${escapeText(String(value))}</formula>`).join('') ?? '';
  return `<cfRule ${attrs.join(' ')}>${body}</cfRule>`;
}

function automaticPriority(groups: readonly ConditionalFormattingOptions[]) {
  let next = 1;
  let missing = 0;
  for (const { rules } of groups) {
    for (const { priority } of rules) {
      if (priority === undefined) missing++;
      else next = Math.max(next, priority + 1);
    }
  }
  if (next + missing - 1 <= MAX_RULE_PRIORITY) return () => next++;

  // When explicit priorities reach the XML limit, use the available gaps in
  // sheet order. Keep every explicit value and the ordering of implicit rules.
  const used = new Set<number>();
  for (const { rules } of groups)
    for (const { priority } of rules) if (priority !== undefined) used.add(priority);
  next = 1;
  return () => {
    while (used.has(next)) next++;
    if (next > MAX_RULE_PRIORITY) throw new RangeError('No conditional priority available');
    return next++;
  };
}

export function conditionalXml(
  groups: readonly ConditionalFormattingOptions[],
  styles: Styles,
  sheetId: number,
): { standard: string; extensions: string } {
  const visual = new VisualWriter(sheetId);
  const nextPriority = automaticPriority(groups);
  const standard = groups
    .map(({ ref, rules }) => {
      const anchor = Range.parse(ref.split(' ')[0]!).tl;
      const body = rules
        .map((rule) => ruleXml(rule, anchor, rule.priority ?? nextPriority(), styles, visual, ref))
        .join('');
      return body ? `<conditionalFormatting sqref="${ref}">${body}</conditionalFormatting>` : '';
    })
    .join('');
  return { standard, extensions: visual.xml() };
}

function flag(value: string | undefined, fallback = false): boolean {
  if (value === undefined) return fallback;
  if (value === 'true' || value === '1') return true;
  if (value === 'false' || value === '0') return false;
  return invalid();
}
function readRule(
  node: XmlNode,
  styles: readonly CellStyle[],
  visual: VisualReader,
  ref: string,
): ConditionalFormattingRule {
  const {
    type,
    priority,
    dxfId,
    stopIfTrue,
    operator,
    timePeriod,
    text,
    rank,
    percent,
    bottom,
    aboveAverage,
  } = node.attrs;
  const style =
    dxfId === undefined
      ? undefined
      : /^\d+$/.test(dxfId)
        ? (styles[Number(dxfId)] ?? invalid())
        : invalid();
  const common = {
    priority: Number(priority),
    ...(style && { style }),
    ...(stopIfTrue !== undefined && { stopIfTrue: flag(stopIfTrue) }),
  };
  if (type === 'colorScale' || type === 'dataBar' || type === 'iconSet')
    return { ...common, ...visual.read(node, ref) };
  const formulas = children(node, 'formula');
  if (formulas.length !== node.children.length) invalid('UNSUPPORTED');
  const values = formulas.length ? { formulae: formulas.map((n) => decodeText(n.text)) } : {};
  switch (type) {
    case 'expression':
      return { type, ...common, ...values };
    case 'cellIs':
      return { type, ...common, ...values, operator: (operator ?? 'equal') as CellIsOperators };
    case 'top10':
      return {
        type,
        ...common,
        rank: Number(rank ?? 10),
        percent: flag(percent),
        bottom: flag(bottom),
      };
    case 'aboveAverage':
      return { type, ...common, aboveAverage: flag(aboveAverage, true) };
    case 'timePeriod':
      return { type, ...common, ...values, timePeriod: timePeriod as TimePeriodTypes };
    default:
      if (textConditions.includes(type as ContainsTextOperators))
        return {
          type: 'containsText',
          operator: type as ContainsTextOperators,
          ...common,
          ...values,
          ...(text !== undefined && { text: decodeText(text) }),
        };
      return invalid('UNSUPPORTED');
  }
}

export function readConditionals(
  root: XmlNode,
  styles: readonly CellStyle[],
  budget: Budget,
): ConditionalFormattingOptions[] {
  const visual = new VisualReader(child(root, 'extLst'), budget);
  const groups: ConditionalFormattingOptions[] = [];
  for (const node of children(root, 'conditionalFormatting')) {
    const ref = node.attrs.sqref ?? invalid();
    budget.take('maxConditionalRanges', ref.trim().split(/\s+/).length);
    const rules = children(node, 'cfRule');
    if (rules.length !== node.children.length) invalid('UNSUPPORTED');
    const icons = visual.icons.get(ref);
    if (icons) {
      rules.push(...icons);
      visual.icons.delete(ref);
    }
    const parsed = rules.map((item) => readRule(item, styles, visual, ref));
    if (icons) parsed.sort((a, b) => a.priority! - b.priority!);
    groups.push({ ref, rules: parsed });
  }
  for (const [ref, rules] of visual.icons)
    groups.push({ ref, rules: rules.map((item) => readRule(item, styles, visual, ref)) });
  visual.finish();
  return groups;
}
