import { outline } from './axis.js';
import { copyColor, type Color } from './style.js';

export interface WorksheetProperties {
  defaultRowHeight: number;
  defaultColWidth?: number;
  outlineLevelRow: number;
  outlineLevelCol: number;
  outlineProperties?: { summaryBelow: boolean; summaryRight: boolean };
  tabColor?: Color;
  dyDescent: number;
  showGridLines?: boolean;
}

export function sheetProperties(input: Partial<WorksheetProperties> = {}): WorksheetProperties {
  const properties = {
    defaultRowHeight: 15,
    outlineLevelCol: 0,
    outlineLevelRow: 0,
    dyDescent: 55,
    ...input,
  };
  const {
    defaultRowHeight,
    defaultColWidth,
    outlineLevelRow,
    outlineLevelCol,
    tabColor,
    dyDescent,
  } = properties;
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
  const settings = properties.outlineProperties;
  if (settings !== undefined) {
    if (!settings || typeof settings !== 'object' || Array.isArray(settings))
      throw new TypeError('Invalid outline settings');
    const { summaryBelow = true, summaryRight = true } = settings;
    if (typeof summaryBelow !== 'boolean' || typeof summaryRight !== 'boolean')
      throw new TypeError('Invalid outline summary flag');
    properties.outlineProperties = { summaryBelow, summaryRight };
  }
  if (tabColor) properties.tabColor = copyColor(tabColor);
  return properties;
}
