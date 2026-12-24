import type {XlsxWorksheetColumnRangeModel} from './spreadsheetTypes.js';

export function columnRangeCommand(sheetId: string, min: number, max: number,
  range: XlsxWorksheetColumnRangeModel) {
  const {width, styleIndex, hidden, bestFit, customWidth, phonetic, collapsed, outlineLevel} = range;
  return {
    kind: 'sheet.setColumnProperties' as const, sheetId, min, max,
    ...(width !== undefined && {width}),
    ...(styleIndex !== undefined && {styleIndex}),
    ...(hidden && {hidden}), ...(bestFit && {bestFit}), ...(customWidth && {customWidth}),
    ...(phonetic && {phonetic}), ...(collapsed && {collapsed}),
    ...(outlineLevel > 0 && {outlineLevel}),
  };
}
