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
import { optionalField } from '@mokrew/contracts/field-values';
import { isList } from './array.js';
import type { XlsxCellValue, XlsxWorksheetModel } from './spreadsheetTypes.js';
import type { OoxmlArchiveEntries } from '@mokrew/document/opc/ooxml/index';
import { parseXlsxCellRangeReference } from './cellReference.js';
import { applyXlsxWorksheetColumnPropertiesEdits, applyXlsxWorksheetRowPropertiesEdits } from './worksheetDimensionEditor.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { sheetAxes, sheetColumnPixels, sheetColumnWidth } from '@mokrew/document/sheet-layout';

import { sheetTextLayout, sheetTextPadding, type SheetTextStyle, type SheetRichText } from '@mokrew/xlsx-shared/text-layout';
import { parseXlsxSharedStringTable } from './sharedStrings.js';
import { previewCellStyle, previewTextDetails } from './cellPresentation.js';

type MetricFont = {name?:string;size?:number;bold?:boolean;italic?:boolean};
export type LayoutMetrics = {
    gridRuler?(font:MetricFont|undefined): {digitWidth:number;scale:number}|undefined;
    measureText(input: {text:string; font:{family:string;sizePoints:number;bold:boolean;italic:boolean}}):
        number | {width:number;lineHeight?:number};
};
export type AutoFitOptions = {layoutMetrics?:LayoutMetrics;maxMeasuredCells?:number};
export type AutoFitEdit = {
    sheetId:string;min:number;max:number;
    minWidth?:number;maxWidth?:number;minHeight?:number;maxHeight?:number;
};
export type LayoutCell = {
    row:number;column:number;value?:XlsxCellValue;style?:SheetTextStyle;richText?:SheetRichText;
};
type LayoutRow = {index:number;cells:readonly LayoutCell[]};
type LayoutSheet = Pick<XlsxWorksheetModel,'format'|'mergedRanges'> & {
    rows: readonly {index:number;customHeight?:boolean;hidden?:boolean}[];
    layout?: {normalFont?:MetricFont};
    columnRanges?:readonly {min:number;max:number;width?:number;hidden?:boolean}[];
};

const DEFAULT_MAX_AUTOFIT_COLUMNS = 256;
const DEFAULT_MAX_AUTOFIT_ROWS = 2_048;
const DEFAULT_MAX_MEASURED_CELLS = 100_000;
const PIXELS_PER_POINT = 96 / 72;

export function xlsxColumnWidthToPixels(width: number, maximumDigitWidth: number) {
    positiveFinite(maximumDigitWidth, 'maximum digit width');
    finiteInRange(width, 0, 255, 'column width');
    return sheetColumnPixels(width, maximumDigitWidth);
}

export function measureXlsxColumnDigitWidth(font: MetricFont|undefined, metrics: LayoutMetrics|undefined) {
    if (!metrics || !font) return 7;
    const widths = Array.from('0123456789', digit => measure(metrics, digit, { font }).width);
    return Math.max(1, Math.round(Math.max(...widths)));
}

export function applyXlsxAutoFitColumnsEdit(entries: Map<string, Uint8Array>, edit: AutoFitEdit, options: AutoFitOptions = {}) {
    const changes = packageFitPlan(entries, edit, 'column', options).filter(edit => edit.min !== undefined);
    if (changes.length) applyXlsxWorksheetColumnPropertiesEdits(entries, changes);
    return Object.freeze(changes.map(({ min: column, width }) => Object.freeze({ column, width })));
}

export function applyXlsxAutoFitRowsEdit(entries: Map<string, Uint8Array>, edit: AutoFitEdit, options: AutoFitOptions = {}) {
    const changes = packageFitPlan(entries, edit, 'row', options).filter(edit => edit.row !== undefined);
    if (changes.length) applyXlsxWorksheetRowPropertiesEdits(entries, changes);
    return Object.freeze(changes.map(({ row, height }) => Object.freeze({ row, height })));
}

function packageFitPlan(entries: OoxmlArchiveEntries, edit: AutoFitEdit, axis: 'column'|'row', options: AutoFitOptions) {
    const worksheet = parseXlsxWorksheetModel(entries, edit.sheetId);
    const strings=parseXlsxSharedStringTable(entries)?.items??[];
    const byRow=new Map<number,{index:number;cells:LayoutCell[]}>();
    for(const c of worksheet.cells){
      const presentation=worksheet.cellPresentations?.get(c.reference);
      const {content}=c;
      const value=content?.kind==='sharedString'?strings[content.index]?.text:
        content?.kind==='inlineString'?content.value.text:
        content?.kind==='error'?content.code:
        content?.kind==='date'?content.iso:content?.value;
      const row=byRow.get(c.row)??{index:c.row,cells:new Array<LayoutCell>()};
      row.cells.push({row:c.row,column:c.column,...optionalField('value', presentation?.numberFormatEvaluation?.text??value),
        ...optionalField('style', presentation?.resolvedStyle&&previewCellStyle(presentation.resolvedStyle,presentation.numberFormatEvaluation)),
        ...previewTextDetails(c,strings,worksheet.phoneticProperties)});
      byRow.set(c.row,row);
    }
    const rows=byRow.values();
    const digitWidth = measureXlsxColumnDigitWidth(worksheet.layout.normalFont, options.layoutMetrics);
    return planXlsxAutoFit(worksheet, rows, edit, axis, digitWidth, options);
}

export function planXlsxAutoFit(worksheet: XlsxWorksheetModel, rows: Iterable<LayoutRow, void, void>, edit: AutoFitEdit, axis: 'column'|'row', digitWidth: number, options: AutoFitOptions) {
    const range = validateAutoFitRange(edit, axis, axis === 'column' ? DEFAULT_MAX_AUTOFIT_COLUMNS : DEFAULT_MAX_AUTOFIT_ROWS);
    const metrics = requiredLayoutMetrics(options.layoutMetrics);
    assertMeasuredCellBudget(worksheet, range, axis, options.maxMeasuredCells);
    const dimensions = new Map<number, number>();
    const contains = mergedCellLookup(worksheet);
    const measure = sheetMeasure(metrics);
    const hiddenRows = new Set(worksheet.rows.filter(row=>row.hidden || row.height===0).map(row=>row.index));
    const { columns } = sheetAxes({ ...worksheet.format, columns: worksheet.columnRanges, columnDigitWidth: digitWidth });
    for (const row of rows) {
        if (hiddenRows.has(row.index) || axis === 'row' && (row.index < range.min || row.index > range.max)) continue;
        for (const cell of row.cells) {
            const index = axis === 'column' ? cell.column : cell.row;
            if (index < range.min || index > range.max || cell.value === '' || cell.value == null
                || contains(cell.row, cell.column)) continue;
            const width = columns.size(cell.column);
            if (!width) continue;
            const layout = sheetTextLayout(String(cell.value), cell.style ?? {}, cell.richText, axis === 'column' ? Infinity : width, measure);
            const measured = axis === 'column'
                ? clamp(sheetColumnWidth(Math.ceil(layout.boxWidth + layout.indent + 2 * sheetTextPadding.horizontal), digitWidth),
                    edit.minWidth ?? 0, edit.maxWidth ?? 255)
                : clamp(Math.ceil((layout.boxHeight + sheetTextPadding.vertical) / PIXELS_PER_POINT * 20) / 20,
                    edit.minHeight ?? 0, edit.maxHeight ?? 409.5);
            dimensions.set(index, Math.max(dimensions.get(index) ?? 0, measured));
        }
    }
    return [...dimensions.entries()].sort(([left], [right]) => left - right).map(([index, size]) =>
        axis === 'column'
            ? { kind: 'sheet.setColumnProperties', sheetId: edit.sheetId, min: index, max: index,
                width: size, bestFit: true, customWidth: true }
            : { kind: 'sheet.setRowProperties', sheetId: edit.sheetId, row: index, height: size, customHeight: true });
}

export function projectImplicitXlsxRowHeights(worksheet: LayoutSheet|undefined, rows: readonly LayoutRow[], digitWidth: number, metrics: LayoutMetrics|undefined) {
    const heights = new Map<number,number>();
    if (!metrics || !worksheet?.format) return heights;
    const fixed = new Set(worksheet.rows.filter(row => row.customHeight || row.hidden).map(row => row.index));
    const format = worksheet.format;
    const contains = mergedCellLookup(worksheet);
    const { columns } = sheetAxes({ ...format, ...optionalField('columns', worksheet.columnRanges), columnDigitWidth: digitWidth });
    const measure = sheetMeasure(metrics);
    for (const row of rows) {
        if (fixed.has(row.index)) continue;
        for (const cell of row.cells) {
            const { style, richText } = cell;
            if (!cell.value || !style || (!style.textRotation && style.whiteSpace !== 'pre-wrap'
                && (style.fontSize ?? 11) <= (worksheet.layout?.normalFont?.size ?? 11) && !richText)
                || contains(cell.row, cell.column)) continue;
            const width = columns.size(cell.column);
            if (!width) continue;
            const text = sheetTextLayout(String(cell.value), style, richText, width, measure);
            const height = Math.min(409.5, Math.ceil((text.boxHeight + sheetTextPadding.vertical) / PIXELS_PER_POINT * 20) / 20);
            if (height > (heights.get(row.index) ?? format.defaultRowHeight ?? 15)) heights.set(row.index, height);
        }
    }
    return heights;
}

function mergedCellLookup(worksheet: LayoutSheet) {
    const ranges = worksheet.mergedRanges.map(({ reference }) => parseXlsxCellRangeReference(reference));
    return (row: number, column: number) => ranges.some(({ start, end }) =>
        start.row <= row && end.row >= row && start.column <= column && end.column >= column);
}

function sheetMeasure(metrics: LayoutMetrics) {
    return (text: string, style: SheetTextStyle) => {
        const size = measure(metrics, text, { font: {
            ...optionalField('name', style.fontFamily), ...optionalField('size', style.fontSize),
            bold: (style.fontWeight ?? 400) >= 600, italic: style.fontStyle === 'italic',
        } });
        return { width: size.width, height: size.lineHeight };
    };
}

function validateAutoFitRange(edit: AutoFitEdit, axis: 'column'|'row', limit: number) {
    if (!edit || typeof edit !== 'object' || isList(edit) || typeof edit.sheetId !== 'string' || !edit.sheetId)
        throw new TypeError(`XLSX auto-fit ${axis} edit requires a sheetId`);
    const maximum = axis === 'column' ? 16_384 : 1_048_576;
    integerInRange(edit.min, 1, maximum, `${axis} minimum`);
    integerInRange(edit.max, 1, maximum, `${axis} maximum`);
    if (edit.min > edit.max)
        throw new RangeError(`XLSX auto-fit ${axis} range is reversed: ${edit.min}:${edit.max}`);
    if (edit.max - edit.min + 1 > limit)
        throw new RangeError(`XLSX auto-fit cannot measure more than ${limit} ${axis}s per command`);
    if (axis === 'column') {
        optionalFiniteRange(edit.minWidth, 0, 255, 'minimum column width');
        optionalFiniteRange(edit.maxWidth, 0, 255, 'maximum column width');
        if (edit.minWidth !== undefined && edit.maxWidth !== undefined && edit.minWidth > edit.maxWidth)
            throw new RangeError('XLSX auto-fit column width bounds are reversed');
    } else {
        optionalFiniteRange(edit.minHeight, 0, 409.5, 'minimum row height');
        optionalFiniteRange(edit.maxHeight, 0, 409.5, 'maximum row height');
        if (edit.minHeight !== undefined && edit.maxHeight !== undefined && edit.minHeight > edit.maxHeight)
            throw new RangeError('XLSX auto-fit row height bounds are reversed');
    }
    return Object.freeze({ min: edit.min, max: edit.max });
}

function requiredLayoutMetrics(value: LayoutMetrics|undefined) {
    if (!value || typeof value !== 'object' || typeof value.measureText !== 'function')
        throw new Error('XLSX auto-fit requires an injected text-layout measurement capability');
    return value;
}

function measure(metrics: LayoutMetrics, text: string, style: {font:MetricFont}) {
    const font = style?.font ?? {};
    const result = metrics.measureText(Object.freeze({
        text,
        font: Object.freeze({
            family: font.name ?? 'Calibri',
            sizePoints: font.size ?? 11,
            bold: font.bold === true,
            italic: font.italic === true,
        }),
    }));
    const normalized = typeof result === 'number' ? { width: result } : result;
    if (!normalized || !Number.isFinite(normalized.width) || normalized.width < 0)
        throw new Error('XLSX text-layout capability returned an invalid width');
    const lineHeight = normalized.lineHeight ?? ((font.size ?? 11) * PIXELS_PER_POINT * 1.15);
    if (!Number.isFinite(lineHeight) || lineHeight <= 0)
        throw new Error('XLSX text-layout capability returned an invalid line height');
    return Object.freeze({ width: normalized.width, lineHeight });
}

function assertMeasuredCellBudget(model: XlsxWorksheetModel, range: Pick<AutoFitEdit, 'min'|'max'>, axis: 'column'|'row', configuredLimit: number|undefined) {
    const limit = configuredLimit ?? DEFAULT_MAX_MEASURED_CELLS;
    integerInRange(limit, 1, 10_000_000, 'auto-fit measured-cell limit');
    const count = model.cells.reduce((total, cell) => total + ((axis === 'column'
        ? cell.column >= range.min && cell.column <= range.max
        : cell.row >= range.min && cell.row <= range.max) ? 1 : 0), 0);
    if (count > limit)
        throw new RangeError(`XLSX auto-fit cell budget exceeded: ${count} > ${limit}`);
}

function clamp(value: number, minimum: number, maximum: number) {
    return Math.max(minimum, Math.min(maximum, value));
}

function integerInRange(value: number, minimum: number, maximum: number, label: string): void {
    if (!Number.isSafeInteger(value) || value < minimum || value > maximum)
        throw new RangeError(`XLSX ${label} is outside ${minimum}:${maximum}: ${value}`);
}

function optionalFiniteRange(value: number|undefined, minimum: number, maximum: number, label: string) {
    if (value !== undefined)
        finiteInRange(value, minimum, maximum, label);
}

function finiteInRange(value: number, minimum: number, maximum: number, label: string) {
    if (!Number.isFinite(value) || value < minimum || value > maximum)
        throw new RangeError(`XLSX ${label} is outside ${minimum}:${maximum}: ${value}`);
}

function positiveFinite(value: number, label: string) {
    if (!Number.isFinite(value) || value <= 0)
        throw new RangeError(`XLSX ${label} must be positive: ${value}`);
}
