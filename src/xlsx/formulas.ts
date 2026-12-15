import { Range } from '../core/range.js';
import type { Worksheet } from '../core/worksheet.js';
import type { CellFormulaValue, CellSharedFormulaValue } from '../core/value.js';
import { escapeText } from './xml.js';

interface Group {
  index: number;
  range: Range;
  declared: boolean;
}

// Resolve explicit and manually linked groups without modifying the source workbook.
export function formulaGroups(sheet: Worksheet): Map<string, Group> {
  const groups = new Map<string, Group>();
  for (const row of sheet.allocatedRows()) {
    for (const cell of row.allocatedCells()) {
      if (cell.master !== cell) continue;
      const value = cell.value;
      if (!value || typeof value !== 'object') continue;
      if ('sharedFormula' in value) {
        const origin = sheet.findCell(value.sharedFormula);
        const source = origin?.value;
        if (
          !origin ||
          origin.master !== origin ||
          !source ||
          typeof source !== 'object' ||
          !('formula' in source) ||
          'sharedFormula' in source ||
          source.shareType === 'array' ||
          cell.row < origin.row ||
          cell.col < origin.col
        )
          throw new Error('Invalid shared formula master at ' + cell.address);
        const group = groups.get(origin.address);
        if (!group) {
          groups.set(origin.address, {
            index: groups.size,
            range: new Range(origin.row, origin.col, cell.row, cell.col),
            declared: false,
          });
        } else if (!group.range.containsEx(cell)) {
          if (group.declared) throw new Error('Shared formula outside its declared range');
          const { top, left, bottom, right } = group.range;
          group.range = new Range(top, left, Math.max(bottom, cell.row), Math.max(right, cell.col));
        }
      } else if ('formula' in value && value.shareType) {
        const range = Range.parse(value.ref!);
        if (range.tl !== cell.address)
          throw new Error('Shared or array formula must start at the top left');
        if (value.shareType === 'shared')
          groups.set(cell.address, { index: groups.size, range, declared: true });
      }
    }
  }
  return groups;
}

export function formulaXml(
  address: string,
  value: CellFormulaValue | CellSharedFormulaValue,
  groups: ReadonlyMap<string, Group>,
): string {
  if ('sharedFormula' in value)
    return `<f t="shared" si="${groups.get(value.sharedFormula)!.index}"/>`;
  const text = escapeText(value.formula);
  const group = groups.get(address);
  if (group) return `<f t="shared" ref="${group.range.range}" si="${group.index}">${text}</f>`;
  if (value.shareType === 'array') return `<f t="array" ref="${value.ref}">${text}</f>`;
  return `<f>${text}</f>`;
}
