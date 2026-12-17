// @ts-nocheck
import { xlsxCalendarSystem } from '../spreadsheet/dateSerial.js';
import { formatXlsxCellReference, parseXlsxCellReference } from '../spreadsheet/cellReference.js';
import { parseXlsxCurrencyEntry } from '../spreadsheet/currencyEntry.js';
import { resolveXlsxStyle } from '../spreadsheet/styles.js';
import { evaluateXlsxNumberFormat, parseXlsxNumberFormat } from '../spreadsheet/numberFormat.js';
import { previewCellStyle, previewNumberFormatColor } from '../spreadsheet/cellPresentation.js';
import { xlsxCellDisplayPresentation } from '../spreadsheet/worksheetModel.js';

export function xlsxNumberFormatSource(cell, sharedStrings) {
    const content = cell?.content;
    if (content?.kind === 'number' || content?.kind === 'formulaString') return content.value;
    if (content?.kind === 'inlineString') return content.value.text;
    if (content?.kind === 'sharedString') return sharedStrings[content.index]?.text;
}

export function readXlsxNumberFormatPreview(ast, request) {
    const sheet = ast.worksheets.get(request.sheet);
    if (!sheet || sheet.opaqueSource) throw new Error('XLSX worksheet is unavailable');
    const point = parseXlsxCellReference(request.cell);
    const ref = formatXlsxCellReference(point);
    if (request.action === 'currency-entry') {
        if (typeof request.input !== 'string' || request.input.length > 128) return {};
        const latest = sheetNumberFormatRanges(ast,sheet.id).findLast(({ range }) =>
            point.row >= range.start.row && point.row <= range.end.row && point.column >= range.start.column && point.column <= range.end.column);
        const source = sheet.cellPresentations.get(ref)?.resolvedStyle;
        const row = sheet.rows.find(item => item.index === point.row && item.customFormat);
        const column = sheet.columnRanges.find(item => item.min <= point.column && item.max >= point.column);
        const inherited = () => resolveXlsxStyle(ast.textResources?.styles,ast.textResources?.theme,row?.styleIndex??column?.styleIndex??0);
        const format = latest?.format.source ?? (source ?? inherited()).numberFormat.code;
        const locale = typeof request.locale === 'string' && Intl.NumberFormat.supportedLocalesOf(request.locale).length
            ? request.locale : 'en-US';
        const value = parseXlsxCurrencyEntry(request.input,format,locale);
        return value === undefined ? {} : { value };
    }
    if (typeof request.code !== 'string' || !request.code.trim()) throw new Error('XLSX number format is empty');
    const code = parseXlsxNumberFormat(request.code);
    const cell = sheet.cells.find(item => item.reference === ref);
    const content = cell?.content;
    if (content?.kind === 'error') return { text: content.code };
    if (content?.kind === 'boolean') return { text: content.value ? 'TRUE' : 'FALSE' };
    if (content?.kind === 'date') {
        const result=xlsxCellDisplayPresentation(content,code,xlsxCalendarSystem(ast.workbook));
        return {text:result.displayValue,color:previewNumberFormatColor(result.numberFormatEvaluation?.color),sample:false};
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

export function sheetNumberFormatRanges(ast, sheetId) {
    return ast.numberFormatRanges.filter(range => range.sheetId === sheetId);
}

export function applyXlsxNumberFormatToPreviewCell(cell, value, format, dateSystem, resolvedStyle) {
    const presentation = typeof value === 'number' ? xlsxCellDisplayPresentation({kind:'number',value},format,dateSystem) : {};
    const display = presentation.numberFormatEvaluation ?? evaluateXlsxNumberFormat(value, format, { dateSystem });
    const color = resolvedStyle ? previewCellStyle(resolvedStyle, display).color : previewNumberFormatColor(display.color);
    const { temporal: _priorTemporal, ...rest } = cell;
    return { ...rest, value: display.text, ...(presentation.temporal ? { temporal:presentation.temporal } : {}), style: { ...cell.style,
        numberFormat: typeof format === 'string' ? format : format.source, color } };
}

export function projectXlsxNumberFormatRows(ast, sheet, rows, ranges = sheetNumberFormatRanges(ast, sheet.id)) {
    if (!ranges.length) return rows;
    const byRef = new Map(sheet.cells.map(cell => [cell.reference, cell]));
    return rows.map(row => ({ ...row, cells: row.cells.map(cell => {
        const { row, column } = cell;
        const edit = ranges.findLast(({ range }) => range.start.row <= row && range.end.row >= row
            && range.start.column <= column && range.end.column >= column);
        if (!edit) return cell;
        const semantic = byRef.get(cell.ref);
        if (semantic?.content?.kind==='date') {
            const display=xlsxCellDisplayPresentation(semantic.content,edit.format,xlsxCalendarSystem(ast.workbook));
            return {...cell,value:display.displayValue,temporal:display.temporal,style:{...cell.style,numberFormat:edit.format.source}};
        }
        const value = xlsxNumberFormatSource(semantic, ast.sharedStrings);
        if (value === undefined || cell.dataType) return { ...cell, style: { ...cell.style, numberFormat: edit.format.source } };
        const base = sheet.cellPresentations.get(cell.ref)?.resolvedStyle;
        return applyXlsxNumberFormatToPreviewCell(cell, value, edit.format, xlsxCalendarSystem(ast.workbook), base);
    }) }));
}
