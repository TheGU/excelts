import { looseFlag, looseNumber } from './loose.js';
import type { Editable } from './field-editor.js';
import { outline } from './axis.js';
import { copyColor, type Color } from './style.js';

export interface WorksheetProperties {
  defaultRowHeight: number;
  defaultColWidth?: number;
  outlineLevelRow: number;
  outlineLevelCol: number;
  outlineProperties?: { summaryBelow: boolean; summaryRight: boolean };
  tabColor?: Editable<Color>;
  dyDescent: number;
  showGridLines?: boolean;
}

type OutlineSettings = NonNullable<WorksheetProperties['outlineProperties']>;

export function copyOutlineSettings(input: OutlineSettings): OutlineSettings {
  if (!input || typeof input !== 'object' || Array.isArray(input))
    throw new TypeError('Invalid outline settings');
  const summaryBelow = looseFlag(input.summaryBelow) ?? true;
  const summaryRight = looseFlag(input.summaryRight) ?? true;
  if (typeof summaryBelow !== 'boolean' || typeof summaryRight !== 'boolean')
    throw new TypeError('Invalid outline summary flag');
  return { summaryBelow, summaryRight };
}

// Read caller-owned values once. The live record shares nested settings,
// while the opening XML and model snapshots use the validated copy.
export function prepareSheetProperties(
  input: Partial<WorksheetProperties> = {},
  copies?: {
    outline(input: OutlineSettings): OutlineSettings;
    color(input: Color): Editable<Color>;
  },
) {
  const defaultRowHeight = looseNumber(input.defaultRowHeight) ?? 15;
  // ExcelJS writes no default width for zero.
  const width = looseNumber(input.defaultColWidth);
  const defaultColWidth = width === 0 ? undefined : width;
  const outlineLevelRow = looseNumber(input.outlineLevelRow) ?? 0;
  const outlineLevelCol = looseNumber(input.outlineLevelCol) ?? 0;
  const tabColor = input.tabColor ?? undefined;
  const outlineProperties = input.outlineProperties ?? undefined;
  const dyDescent = looseNumber(input.dyDescent) ?? 55;
  const showGridLines = looseFlag(input.showGridLines);
  const live: WorksheetProperties = {
    defaultRowHeight,
    outlineLevelRow,
    outlineLevelCol,
    dyDescent,
  };
  if (defaultColWidth !== undefined) live.defaultColWidth = defaultColWidth;
  if (showGridLines !== undefined) {
    if (typeof showGridLines !== 'boolean') throw new TypeError('Invalid grid line flag');
    live.showGridLines = showGridLines;
  }
  outline(outlineLevelCol);
  outline(outlineLevelRow);
  if (!Number.isFinite(defaultRowHeight) || defaultRowHeight < 0 || defaultRowHeight > 409)
    throw new RangeError('Invalid default row height');
  if (
    defaultColWidth !== undefined &&
    (!Number.isFinite(defaultColWidth) || defaultColWidth <= 0 || defaultColWidth > 255)
  )
    throw new RangeError('Invalid default column width');
  if (!Number.isFinite(dyDescent) || dyDescent < 0) throw new RangeError('Invalid font descent');
  const captured = { ...live };
  if (outlineProperties !== undefined) {
    live.outlineProperties = outlineProperties;
    captured.outlineProperties = copies
      ? copies.outline(outlineProperties)
      : Object.freeze(copyOutlineSettings(outlineProperties));
  }
  if (tabColor !== undefined) {
    live.tabColor = tabColor;
    captured.tabColor = copies ? copies.color(tabColor) : copyColor(tabColor);
  }
  return { live, captured: Object.freeze(captured) };
}

export function sheetProperties(input: Partial<WorksheetProperties>): WorksheetProperties {
  return prepareSheetProperties(input).captured;
}
