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
import { xlsxCalendarSystem } from '../spreadsheet/dateSerial.js';
import { formatXlsxCellReference, parseXlsxCellReference } from '../spreadsheet/cellReference.js';
import { parseXlsxCurrencyEntry } from '../spreadsheet/currencyEntry.js';
import { resolveXlsxStyle } from '../spreadsheet/styles.js';
import { evaluateXlsxNumberFormat, parseXlsxNumberFormat } from '../spreadsheet/numberFormat.js';
import { previewNumberFormatColor } from '../spreadsheet/cellPresentation.js';
import { xlsxCellDisplayPresentation } from '../spreadsheet/worksheetModel.js';

import type { CalculationCell, StringTable } from '../spreadsheet/calculationTypes.js';
import type { XlsxCellRangeReference } from '@mokrew/document/opc/ooxml/index';

export type AppliedFormat = { range:Pick<XlsxCellRangeReference,'start'|'end'>;format:{source:string} };
type FormatView = {workbook:Parameters<typeof xlsxCalendarSystem>[0];numberFormatRanges?:readonly (AppliedFormat & {sheetId:string})[]};
type FormatReader = FormatView & {
    sharedStrings?:StringTable;
    textResources?:import('../spreadsheet/styles.js').StyleResources;
    worksheets:ReadonlyMap<string,{
        id?:string;opaqueSource?:boolean;cells:readonly CalculationCell[];
        cellPresentations:ReadonlyMap<string,{resolvedStyle?:TextStyle}>;
        rows:readonly {index:number;styleIndex?:number;customFormat?:boolean}[];
        columnRanges:readonly {min:number;max:number;styleIndex?:number}[];
    }>;
};
type FormatQuery = {sheet?:string;cell?:string;action?:string;input?:string;locale?:string;code?:string};
type StyledCell = {ref:string;row:number;column:number;style?:object;dataType?:object;temporal?:object};
type TextStyle = {font?:{color?:{rgb?:string}};numberFormat?:{code?:string}};
type CellFormat = string | ReturnType<typeof parseXlsxNumberFormat>;

export function xlsxNumberFormatSource(cell: Pick<CalculationCell,'content'> | undefined, sharedStrings: StringTable) {
    const content = cell?.content;
    if (content?.kind === 'number' || content?.kind === 'formulaString') return content.value;
    if (content?.kind === 'inlineString' && 'text' in content.value) return content.value.text;
    if (content?.kind === 'sharedString') return sharedStrings[content.index]?.text;
    return undefined;
}

export function readXlsxNumberFormatPreview(ast: FormatReader, request: FormatQuery) {
    if (!request.sheet || !request.cell) throw new Error('XLSX worksheet is unavailable');
    const sheet = ast.worksheets.get(request.sheet);
    if (!sheet || sheet.opaqueSource) throw new Error('XLSX worksheet is unavailable');
    const point = parseXlsxCellReference(request.cell);
    const ref = formatXlsxCellReference(point);
    if (request.action === 'currency-entry') {
        if (typeof request.input !== 'string' || request.input.length > 128) return {};
        const latest = sheetNumberFormatRanges(ast,sheet.id??request.sheet).findLast(({ range }) =>
            point.row >= range.start.row && point.row <= range.end.row && point.column >= range.start.column && point.column <= range.end.column);
        const source = sheet.cellPresentations.get(ref)?.resolvedStyle;
        const row = sheet.rows.find((item) => item.index === point.row && item.customFormat);
        const column = sheet.columnRanges.find((item) => item.min <= point.column && item.max >= point.column);
        const inherited = () => resolveXlsxStyle(ast.textResources?.styles,ast.textResources?.theme,row?.styleIndex??column?.styleIndex??0);
        const format = latest?.format.source ?? (source ?? inherited()).numberFormat?.code ?? 'General';
        const locale = typeof request.locale === 'string' && Intl.NumberFormat.supportedLocalesOf(request.locale).length
            ? request.locale : 'en-US';
        const value = parseXlsxCurrencyEntry(request.input,format,locale);
        return value === undefined ? {} : { value };
    }
    if (typeof request.code !== 'string' || !request.code.trim()) throw new Error('XLSX number format is empty');
    const code = parseXlsxNumberFormat(request.code);
    const cell = sheet.cells.find((item) => item.reference === ref);
    const content = cell?.content;
    if (content?.kind === 'error') return { text: content.code };
    if (content?.kind === 'boolean') return { text: content.value ? 'TRUE' : 'FALSE' };
    if (content?.kind === 'date') {
        const result=xlsxCellDisplayPresentation(content,code,xlsxCalendarSystem(ast.workbook));
        return {text:result.displayValue,color:previewNumberFormatColor(result.numberFormatEvaluation && 'color' in result.numberFormatEvaluation ? result.numberFormatEvaluation.color : undefined),sample:false};
    }
    const value = xlsxNumberFormatSource(cell, ast.sharedStrings??[]);
    const format = evaluateXlsxNumberFormat(value ?? 1234.567, code, {
        dateSystem: xlsxCalendarSystem(ast.workbook),
        ...optionalField('locale', typeof request.locale === 'string' && request.locale ? request.locale : undefined),
    });
    const source = sheet.cellPresentations.get(ref)?.resolvedStyle;
    const color = previewNumberFormatColor(format.color,source?.font?.color?.rgb);
    return { text: format.text, color, sample: value === undefined };
}

export function sheetNumberFormatRanges(ast: FormatView, sheetId: string) {
    return ast.numberFormatRanges?.filter(range => range.sheetId === sheetId) ?? [];
}

export function applyXlsxNumberFormatToPreviewCell<C extends {style?:object;temporal?:object;rawValue?:string|boolean|number}>(cell:C, value: number|string, format: CellFormat, dateSystem: '1900' | '1904' | 'strict1900', resolvedStyle?:TextStyle) {
    const presentation = typeof value === 'number' ? xlsxCellDisplayPresentation({kind:'number',value},format,dateSystem) : {};
    const display = presentation.numberFormatEvaluation ?? evaluateXlsxNumberFormat(value, format, { dateSystem });
    const color = previewNumberFormatColor('color' in display ? display.color : undefined,resolvedStyle?.font?.color?.rgb);
    const { temporal: _priorTemporal, ...rest } = cell;
    return { ...rest, value: display.text, ...(presentation.temporal ? { temporal:presentation.temporal } : {}), style: { ...cell.style,
        numberFormat: typeof format === 'string' ? format : format.source, color } };
}

export function projectXlsxNumberFormatRows<C extends StyledCell>(
    ast:FormatView & {sharedStrings?:StringTable},
    sheet:{id?:string;cells:readonly CalculationCell[];cellPresentations:ReadonlyMap<string,{resolvedStyle?:TextStyle}>},
    rows: {index:number;cells:C[]}[], ranges:readonly AppliedFormat[] = sheetNumberFormatRanges(ast, sheet.id ?? ''),
) {
    if (!ranges.length) return rows;
    const formats=new Map(ranges.map(({format})=>[format,parseXlsxNumberFormat(format.source)]));
    const byRef = new Map(sheet.cells.map((cell) => [cell.reference, cell]));
    return rows.map(row => ({ ...row, cells: row.cells.map((cell) => {
        const { row, column } = cell;
        const edit = ranges.findLast(({ range }) => range.start.row <= row && range.end.row >= row
            && range.start.column <= column && range.end.column >= column);
        if (!edit) return cell;
        const format=formats.get(edit.format);
    if (!format) return cell;
        const semantic = byRef.get(cell.ref);
        if (semantic?.content?.kind==='date') {
            const display=xlsxCellDisplayPresentation(semantic.content,format,xlsxCalendarSystem(ast.workbook));
            return {...cell,value:display.displayValue,temporal:display.temporal,style:{...cell.style,numberFormat:edit.format.source}};
        }
        const value = xlsxNumberFormatSource(semantic, ast.sharedStrings??[]);
        if (value === undefined || cell.dataType) return { ...cell, style: { ...cell.style, numberFormat: edit.format.source } };
        const base = sheet.cellPresentations.get(cell.ref)?.resolvedStyle;
        return applyXlsxNumberFormatToPreviewCell(cell, value, format, xlsxCalendarSystem(ast.workbook), base);
    }) }));
}
