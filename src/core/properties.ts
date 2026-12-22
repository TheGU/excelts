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

// Read caller-owned values once. The live record shares nested settings,
// while the opening XML and model snapshots use the validated copy.
export function prepareSheetProperties(input: Partial<WorksheetProperties> = {}) {
  const {
    defaultRowHeight = 15,
    defaultColWidth,
    outlineLevelRow = 0,
    outlineLevelCol = 0,
    tabColor,
    outlineProperties,
    dyDescent = 55,
    showGridLines,
  } = input;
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
  if (!Number.isFinite(defaultRowHeight) || defaultRowHeight <= 0 || defaultRowHeight > 409)
    throw new RangeError('Invalid default row height');
  if (
    defaultColWidth !== undefined &&
    (!Number.isFinite(defaultColWidth) || defaultColWidth <= 0 || defaultColWidth > 255)
  )
    throw new RangeError('Invalid default column width');
  if (!Number.isFinite(dyDescent) || dyDescent < 0) throw new RangeError('Invalid font descent');
  const captured = { ...live };
  if (outlineProperties !== undefined) {
    if (
      !outlineProperties ||
      typeof outlineProperties !== 'object' ||
      Array.isArray(outlineProperties)
    )
      throw new TypeError('Invalid outline settings');
    const { summaryBelow = true, summaryRight = true } = outlineProperties;
    if (typeof summaryBelow !== 'boolean' || typeof summaryRight !== 'boolean')
      throw new TypeError('Invalid outline summary flag');
    live.outlineProperties = outlineProperties;
    captured.outlineProperties = Object.freeze({ summaryBelow, summaryRight });
  }
  if (tabColor !== undefined) {
    live.tabColor = tabColor;
    captured.tabColor = copyColor(tabColor);
  }
  return { live, captured: Object.freeze(captured) };
}

export function sheetProperties(input: Partial<WorksheetProperties>): WorksheetProperties {
  return prepareSheetProperties(input).captured;
}
