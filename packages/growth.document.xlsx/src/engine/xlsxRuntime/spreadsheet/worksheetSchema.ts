/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
export const XLSX_WORKSHEET_CHILD_ORDER = Object.freeze([
    'sheetPr',
    'dimension',
    'sheetViews',
    'sheetFormatPr',
    'cols',
    'sheetData',
    'sheetCalcPr',
    'sheetProtection',
    'protectedRanges',
    'scenarios',
    'autoFilter',
    'sortState',
    'dataConsolidate',
    'customSheetViews',
    'mergeCells',
    'phoneticPr',
    'conditionalFormatting',
    'dataValidations',
    'hyperlinks',
    'printOptions',
    'pageMargins',
    'pageSetup',
    'headerFooter',
    'rowBreaks',
    'colBreaks',
    'customProperties',
    'cellWatches',
    'ignoredErrors',
    'smartTags',
    'drawing',
    'legacyDrawing',
    'legacyDrawingHF',
    'drawingHF',
    'picture',
    'oleObjects',
    'controls',
    'webPublishItems',
    'tableParts',
    'extLst',
]);
const WORKSHEET_CHILD_ORDER_INDEX = new Map(XLSX_WORKSHEET_CHILD_ORDER.map((kind, index) => [kind, index]));
export function xlsxWorksheetChildOrder(kind: string) {
    return WORKSHEET_CHILD_ORDER_INDEX.get(kind);
}

export function requireWorksheetChildOrder(kind: string): number {
    const index = xlsxWorksheetChildOrder(kind);
    if (index === undefined) throw new Error(`Unknown XLSX worksheet child: ${kind}`);
    return index;
}
