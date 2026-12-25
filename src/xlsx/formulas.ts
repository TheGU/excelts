import { Range } from '../core/range.js';
import type { Cell } from '../core/cell.js';
import {
  isFormulaFollower,
  isFormulaMaster,
  type CellFormulaValue,
  type CellSharedFormulaValue,
} from '../core/value.js';
import { escapeText } from './xml.js';
import { storedFormula } from './functions.js';

export interface FormulaGroup {
  index: number;
  range: Range;
  declared: boolean;
}

// Resolve explicit and manually linked groups without modifying the source workbook.
export function recordFormulaGroup(cell: Cell, groups: Map<string, FormulaGroup>): void {
  const value = cell.value;
  if (!value || typeof value !== 'object') return;
  if (isFormulaFollower(value)) {
    const { origin, ref } = cell.worksheet.checkedFormulaMaster(cell, value.sharedFormula);
    const group = groups.get(origin.address);
    if (!group) {
      groups.set(origin.address, {
        index: groups.size,
        range: inferredRange(origin, cell, ref),
        declared: false,
      });
    } else if (!group.range.containsEx(cell)) {
      if (group.declared) throw new Error('Shared formula outside its declared range');
      const { top, left, bottom, right } = group.range;
      group.range = new Range(top, left, Math.max(bottom, cell.row), Math.max(right, cell.col));
    }
  } else if (isFormulaMaster(value) && value.shareType) {
    const range = Range.parse(value.ref!);
    if (range.tl !== cell.address)
      throw new Error('Shared or array formula must start at the top left');
    if (value.shareType === 'shared')
      groups.set(cell.address, { index: groups.size, range, declared: true });
  }
}

// A master without a share type can still name the range of its group.
function inferredRange(origin: Cell, follower: Cell, ref: string | undefined): Range {
  const declared = ref === undefined ? undefined : Range.parse(ref);
  const hint = declared?.tl === origin.address ? declared : undefined;
  return new Range(
    origin.row,
    origin.col,
    Math.max(follower.row, hint?.bottom ?? 0),
    Math.max(follower.col, hint?.right ?? 0),
  );
}

export function formulaXml(
  address: string,
  value: CellFormulaValue | CellSharedFormulaValue,
  groups: ReadonlyMap<string, FormulaGroup>,
): string {
  if (isFormulaFollower(value))
    return `<f t="shared" si="${groups.get(value.sharedFormula)!.index}"/>`;
  if (!isFormulaMaster(value)) throw new TypeError('Missing formula expression');
  const text = escapeText(storedFormula(value.formula));
  const group = groups.get(address);
  if (group) return `<f t="shared" ref="${group.range.range}" si="${group.index}">${text}</f>`;
  if (value.shareType === 'array') return `<f t="array" ref="${value.ref}">${text}</f>`;
  return `<f>${text}</f>`;
}
