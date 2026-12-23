import type { SpreadsheetReadView, XlsxWorksheetCellModel } from '../spreadsheet/spreadsheetTypes.js';
import { xlsxCalendarSystem } from '../spreadsheet/dateSerial.js';
import { formatXlsxCellReference, parseXlsxCellReference } from '../spreadsheet/cellReference.js';
import { parseXlsxCurrencyEntry } from '../spreadsheet/currencyEntry.js';
import { resolveXlsxStyle } from '../spreadsheet/styles.js';
import { evaluateXlsxNumberFormat, parseXlsxNumberFormat } from '../spreadsheet/numberFormat.js';
import { previewCellStyle, previewNumberFormatColor } from '../spreadsheet/cellPresentation.js';
import { xlsxCellDisplayPresentation } from '../spreadsheet/worksheetModel.js';

export function xlsxNumberFormatSource(cell: Record<string, any> | undefined, sharedStrings: Record<string, any>) {
    const content = cell?.content;
    if (content?.kind === 'number' || content?.kind === 'formulaString') return content.value;
    if (content?.kind === 'inlineString') return content.value.text;
    if (content?.kind === 'sharedString') return sharedStrings[content.index]?.text;
}

export function readXlsxNumberFormatPreview(ast: SpreadsheetReadView, request: Record<string, any>) {
    const sheet = ast.worksheets.get(request.sheet);
    if (!sheet || sheet.opaqueSource) throw new Error('XLSX worksheet is unavailable');
    const point = parseXlsxCellReference(request.cell);
    const ref = formatXlsxCellReference(point);
    if (request.action === 'currency-entry') {
        if (typeof request.input !== 'string' || request.input.length > 128) return {};
        const latest = sheetNumberFormatRanges(ast,sheet.id).findLast(({ range }: Record<string, any>) =>
            point.row >= range.start.row && point.row <= range.end.row && point.column >= range.start.column && point.column <= range.end.column);
        const source = sheet.cellPresentations.get(ref)?.resolvedStyle;
        const row = sheet.rows.find((item: Record<string, unknown>) => item.index === point.row && item.customFormat);
        const column = sheet.columnRanges.find((item: Record<string, any>) => item.min <= point.column && item.max >= point.column);
        const inherited = () => resolveXlsxStyle(ast.textResources?.styles,ast.textResources?.theme,row?.styleIndex??column?.styleIndex??0);
        const format = latest?.format.source ?? (source ?? inherited()).numberFormat.code;
        const locale = typeof request.locale === 'string' && Intl.NumberFormat.supportedLocalesOf(request.locale).length
            ? request.locale : 'en-US';
        const value = parseXlsxCurrencyEntry(request.input,format,locale);
        return value === undefined ? {} : { value };
    }
    if (typeof request.code !== 'string' || !request.code.trim()) throw new Error('XLSX number format is empty');
    const code = parseXlsxNumberFormat(request.code);
    const cell = sheet.cells.find((item: XlsxWorksheetCellModel) => item.reference === ref);
    const content = cell?.content;
    if (content?.kind === 'error') return { text: content.code };
    if (content?.kind === 'boolean') return { text: content.value ? 'TRUE' : 'FALSE' };
    if (content?.kind === 'date') {
        const result=xlsxCellDisplayPresentation(content,code,xlsxCalendarSystem(ast.workbook));
        return {text:result.displayValue,color:previewNumberFormatColor((result.numberFormatEvaluation as Record<string, any>)?.color),sample:false};
    }
    const value = xlsxNumberFormatSource(cell, ast.sharedStrings);
    const format = evaluateXlsxNumberFormat(value ?? 1234.567, code, {
        dateSystem: xlsxCalendarSystem(ast.workbook),
        locale: typeof request.locale === 'string' && request.locale ? request.locale : undefined,
    });
    const source = sheet.cellPresentations.get(ref)?.resolvedStyle;
    const color = source ? previewCellStyle(source, format).color : previewNumberFormatColor(format.color);
    return { text: format.text, color, sample: value === undefined };
}

export function sheetNumberFormatRanges(ast: SpreadsheetReadView, sheetId: string) {
    return ast.numberFormatRanges.filter((range: Record<string, unknown>) => range.sheetId === sheetId);
}

export function applyXlsxNumberFormatToPreviewCell(cell: Record<string, any>, value: number, format: Record<string, any>, dateSystem: '1900' | '1904' | 'strict1900', resolvedStyle: any) {
    const presentation = typeof value === 'number' ? xlsxCellDisplayPresentation({kind:'number',value},format as Parameters<typeof xlsxCellDisplayPresentation>[1],dateSystem) : {};
    const display: Record<string, any> = presentation.numberFormatEvaluation ?? evaluateXlsxNumberFormat(value, format as Parameters<typeof evaluateXlsxNumberFormat>[1], { dateSystem });
    const color = resolvedStyle ? previewCellStyle(resolvedStyle, display).color : previewNumberFormatColor(display.color);
    const { temporal: _priorTemporal, ...rest } = cell;
    return { ...rest, value: display.text, ...(presentation.temporal ? { temporal:presentation.temporal } : {}), style: { ...cell.style,
        numberFormat: typeof format === 'string' ? format : format.source, color } };
}

export function projectXlsxNumberFormatRows(ast: SpreadsheetReadView, sheet: Record<string, any>, rows: any[], ranges = sheetNumberFormatRanges(ast, sheet.id)) {
    if (!ranges.length) return rows;
    const byRef = new Map(sheet.cells.map((cell: XlsxWorksheetCellModel) => [cell.reference, cell]));
    return rows.map(row => ({ ...row, cells: row.cells.map((cell: Record<string, any>) => {
        const { row, column } = cell;
        const edit = ranges.findLast(({ range }: Record<string, any>) => range.start.row <= row && range.end.row >= row
            && range.start.column <= column && range.end.column >= column);
        if (!edit) return cell;
        const semantic = byRef.get(cell.ref) as Record<string, any>;
        if (semantic?.content?.kind==='date') {
            const display=xlsxCellDisplayPresentation(semantic.content,edit.format,xlsxCalendarSystem(ast.workbook));
            return {...cell,value:display.displayValue,temporal:display.temporal,style:{...cell.style,numberFormat:edit.format.source}};
        }
        const value = xlsxNumberFormatSource(semantic as XlsxWorksheetCellModel | undefined, ast.sharedStrings);
        if (value === undefined || cell.dataType) return { ...cell, style: { ...cell.style, numberFormat: edit.format.source } };
        const base = sheet.cellPresentations.get(cell.ref)?.resolvedStyle;
        return applyXlsxNumberFormatToPreviewCell(cell, value, edit.format, xlsxCalendarSystem(ast.workbook), base);
    }) }));
}
