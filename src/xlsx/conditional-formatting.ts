import { VisualWriter, VisualReader } from './visual-rules.js';
import {
  conditionalGroup,
  searchFormula,
  type CapturedFormatting,
  textConditions,
  type ConditionalFormattingOptions,
  type ConditionalFormattingRule,
  type ContainsTextOperators,
  type TimePeriodTypes,
  type CellIsOperators,
} from '../core/conditional-formatting.js';
import type { Editable, EditableStyle } from '../core/field-editor.js';
import type { CellStyle } from '../core/style.js';
import { Range } from '../core/range.js';
import { timeFormula } from './time-period.js';
import { decodeText, escapeText, escapeAttribute } from './xml.js';
import { invalid, optional, type Budget } from './reader/budget.js';
import { child, children, type XmlNode } from './reader/node.js';
import type { Styles } from './styles.js';
import { differentialFormatIds } from './differential.js';
import { storedFormula } from './functions.js';

function textFormula(operator: ContainsTextOperators, text: string, anchor: string): string {
  switch (operator) {
    case 'containsText':
      return searchFormula(text, anchor);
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
  rule: CapturedFormatting['rules'][number],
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
    formulae
      ?.map((value) => `<formula>${escapeText(storedFormula(String(value)))}</formula>`)
      .join('') ?? '';
  return `<cfRule ${attrs.join(' ')}>${body}</cfRule>`;
}

export function conditionalXml(
  groups: readonly CapturedFormatting[],
  styles: Styles,
  sheetId: number,
): { standard: string; extensions: string } {
  const visual = new VisualWriter(sheetId);
  const standard = groups
    .map(({ ref, rules }) => {
      const anchor = Range.parse(ref.split(' ')[0]!).tl;
      const body = rules
        .map((rule) => ruleXml(rule, anchor, rule.priority, styles, visual, ref))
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
  const style = dxfId === undefined ? undefined : styles[Number(dxfId)];
  const common = {
    priority: Number(priority),
    ...(style && { style }),
    ...(stopIfTrue !== undefined && { stopIfTrue: flag(stopIfTrue) }),
  };
  if (type === 'colorScale' || type === 'dataBar' || type === 'iconSet')
    return { ...common, ...visual.read(node, ref) };
  const formulas = children(node, 'formula');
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

// A dxfId references one parsed style object across all worksheets. Create
// its editable copy on first use and discard the lookup after this load.
export function conditionalReader(styles: readonly CellStyle[]) {
  const edits = new Map<CellStyle, EditableStyle>();
  function editableRule({ style, ...fields }: ConditionalFormattingRule) {
    const rule = structuredClone(fields) as Editable<ConditionalFormattingRule>;
    if (style) {
      // A parsed rule holds the format code alone.
      const parsed = style as CellStyle;
      let live = edits.get(parsed);
      if (!live) {
        live = structuredClone(parsed) as EditableStyle;
        // ExcelJS reloads a conditional number format as a record with its ID.
        if (live.numFmt)
          Reflect.set(live, 'numFmt', {
            id: differentialFormatIds.get(parsed) ?? 0,
            formatCode: live.numFmt,
          });
        edits.set(parsed, live);
      }
      rule.style = live;
    }
    return rule;
  }
  return (root: XmlNode, budget: Budget) =>
    readConditionals(root, styles, budget).map(({ ref, rules }) => ({
      ref,
      rules: rules.map(editableRule),
    }));
}

function readConditionals(
  root: XmlNode,
  styles: readonly CellStyle[],
  budget: Budget,
): ConditionalFormattingOptions[] {
  const visual = new VisualReader(child(root, 'extLst'), budget);
  const groups: ConditionalFormattingOptions[] = [];
  const add = (ref: string, nodes: readonly XmlNode[], sorted: boolean) => {
    // Omit only the rules that have no model. One area is enough to check each of them.
    const area = ref.trim().split(/\s+/, 1)[0]!;
    const rules = nodes.flatMap((node) => {
      const rule = optional(() => readRule(node, styles, visual, ref));
      return (rule && optional(() => conditionalGroup({ ref: area, rules: [rule] }))?.rules) ?? [];
    });
    if (sorted) rules.sort((a, b) => (a.priority ?? 0) - (b.priority ?? 0));
    const group = rules.length ? optional(() => conditionalGroup({ ref, rules })) : undefined;
    if (group) groups.push(group);
  };
  for (const node of children(root, 'conditionalFormatting')) {
    const ref = node.attrs.sqref ?? '';
    budget.take('maxConditionalRanges', ref.trim().split(/\s+/).length);
    const rules = children(node, 'cfRule');
    const icons = visual.icons.get(ref) ?? [];
    visual.icons.delete(ref);
    add(ref, [...rules, ...icons], icons.length > 0);
  }
  for (const [ref, rules] of visual.icons) add(ref, rules, false);
  return groups;
}
