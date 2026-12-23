import type { SpreadsheetEdit, SpreadsheetSnapshot, XlsxWorksheetCellModel } from './spreadsheetTypes.js';
import { cellFormulaBar } from './formulaPresentation.js';
import { storedCellFormula } from '../compatibility/formulaEntry.js';
import { cellAt, groupedFormulas } from '../ast/gridIndex.js';
import { formatXlsxCellReference, parseXlsxCellReference } from './cellReference.js';
import { parseXlsxFormula } from './formulaLanguage.js';
import { authoredArrayResult, scalarFormulaContext } from './formulaResult.js';
import { xlsxRangeMoveBounds } from './rangeMove.js';

export function prepareXlsxSpillCommand(ast: SpreadsheetSnapshot, command: SpreadsheetEdit) {
    const sheet = (identifier: string) => ast.workbook.sheets.find(({id,name}) => id === identifier || name === identifier);
    const inspect = (identifier: string, first: string, size = { rows:1, cols:1 }) => {
        const model = ast.worksheets.get(sheet(identifier)?.id!);
        if (!model) return undefined;
        const anchors = groupedFormulas(model.cells).filter(cell => cell.formula?.kind === 'dynamicArray');
        if (!anchors.length) return undefined;
        const start = parseXlsxCellReference(first);
        const end = { row: start.row + size.rows - 1, column: start.column + size.cols - 1 };
        for (const own of anchors) {
            const range = (own.formula! as {kind: string; [property: string]: any}).range;
            const top = Math.max(range.start.row,start.row);
            const left = Math.max(range.start.column,start.column);
            const bottom = Math.min(range.end.row,end.row);
            const right = Math.min(range.end.column,end.column);
            if (top > bottom || left > right) continue;
            if (top !== bottom || left !== right || range.start.row !== top || range.start.column !== left) {
                if (command.kind === 'sheet.moveRange')
                    throw new Error(`不能移动动态数组的溢出区域 ${range.reference}，请先编辑源单元格 ${(own as Record<string, any>).reference}`);
                throw new Error(`XLSX spill range ${range.reference} can only be edited at ${(own as Record<string, any>).reference}`);
            }
            return own;
        }
        return undefined;
    };
    if (command.kind === 'sheet.setRange' && Array.isArray(command.values) && command.values.length && command.values[0]?.length) {
        const touched = inspect(command.sheet,command.startCell,{ rows:command.values.length, cols:command.values[0].length });
        if (touched) throw new Error(`XLSX spill anchor ${(touched as Record<string, any>).reference} must be edited individually`);
    } else if (command.kind === 'sheet.moveRange' || command.kind === 'sheet.copyRange') {
        const {sourceSheetId,destinationSheetId,source,destination,height,width,axis} = xlsxRangeMoveBounds(command);
        if (sourceSheetId === destinationSheetId && source.start.row === destination.start.row && source.start.column === destination.start.column) {
            return {command};
        }
        if (axis && ['formats','validation','column-widths'].includes(command.paste)) return {command};
        const area = {rows:height,cols:width};
        const target = inspect(destinationSheetId,formatXlsxCellReference(destination.start),area);
        if (target) throw new Error(`XLSX spill anchor ${(target as Record<string, any>).reference} must be edited individually`);
        const original = command.paste==='values' ? undefined : inspect(sourceSheetId,formatXlsxCellReference(source.start),area);
        if (original) throw new Error(`XLSX spill range ${(original.formula! as {kind: string; [property: string]: any}).range.reference} contains a dynamic array. Copy its results with Values only.`);
    } else if (command.kind === 'sheet.moveCell' || command.kind === 'sheet.copyCell' && ['all','formulas','values',undefined].includes(command.paste)) {
        const touched = inspect(command.destinationSheetId,command.destinationCell);
        if (touched) {
            throw new Error(`XLSX spill anchor ${(touched as Record<string, any>).reference} must be edited individually`);
        }
        if (command.kind === 'sheet.moveCell' && inspect(command.sourceSheetId,command.sourceCell)) {
            throw new Error(`XLSX spill anchor ${command.sourceCell} must be edited individually`);
        }
    } else if (['sheet.setSharedString','sheet.setRichValue','sheet.insertCellImage'].includes(command.kind!)) {
        const touched = inspect(command.sheetId,command.cell);
        if (touched) throw new Error(`XLSX spill anchor ${(touched as Record<string, any>).reference} must be edited individually`);
    }
    if (command.kind !== 'sheet.setCell' && command.kind !== 'sheet.setTypedCell') return {command};
    const source = sheet(command.sheetId ?? command.sheet);
    if (!source) return {command};
    const survivor = inspect(source.id,command.cell) as { formula: {kind: string; range: {reference: string}} } | undefined;
    let formula = command.formula;
    if (typeof formula?.text === 'string') {
        const model = ast.worksheets.get(source.id);
        const prior = model && cellAt<XlsxWorksheetCellModel>(model.cells,parseXlsxCellReference(command.cell))?.formula;
        // Reconfirming the displayed intersection must preserve its storage spelling.
        const sameIntersection = prior?.kind === 'normal' && prior.text?.includes(':') && formula.text.includes('@') &&
            '=' + formula.text === cellFormulaBar(prior.text, prior.kind);
        const text = sameIntersection ? prior.text : storedCellFormula(formula.text, prior?.text);
        // Confirming just the active formula is not a cache write. A local
        // calculation might not be available to regenerate imported results.
        const entry = command.kind === 'sheet.setCell' && command.value === null && !command.richTextEdits &&
            formula.kind === 'normal' && Object.keys(formula).every(key => key === 'kind' || key === 'text');
        if (survivor && entry && (formula.text === prior.text || text === prior.text)) return {command, confirmed:true};
        // A stored scalar can have the same expression as a new spill.
        // Reconfirming it must not adopt adjacent cells.
        if (formula.kind === 'normal' && !(prior?.kind === 'normal' && prior.text === text)) {
            let tree;
            try {
                tree = parseXlsxFormula(text);
            } catch { /* The formula editor reports the original syntax error. */ }
            // Only fresh, untyped entry may infer array evaluation from
            // operands. Imported, explicitly typed and cached cells retain their mode.
            if (tree && (authoredArrayResult(tree as Parameters<typeof authoredArrayResult>[0], !!survivor) || entry && scalarFormulaContext(tree as Parameters<typeof scalarFormulaContext>[0]).arrayEntry)) {
                const reference = formatXlsxCellReference(parseXlsxCellReference(command.cell));
                formula = { kind: 'dynamicArray', text, range: survivor?.formula.range.reference ?? reference };
            }
        }
        if (text!==command.formula.text) {
            formula={...formula,text};
            command={...command,formula};
        }
    }
    if (!survivor && formula?.kind !== 'dynamicArray') return {command};
    const raw = command.value;
    const content = command.kind === 'sheet.setTypedCell' ? command.content
        : raw === null ? {kind:'blank'} : typeof raw === 'number' ? {kind:'number',value:raw}
            : typeof raw === 'boolean' ? {kind:'boolean',value:raw}
                : formula ? {kind:'formulaString',value:raw} : {kind:'inlineString',value:{kind:'plain',text:raw}};
    if (survivor && formula?.kind === 'dynamicArray' && survivor.formula.range.reference !== formula.range) {
        // The calculator frees the previous spill using the original ownership rectangle.
        formula = { ...formula, range:survivor.formula.range.reference };
    }
    return { command:{kind:'sheet.setTypedCell',sheetId:source.id,cell:command.cell,content,
        ...(formula ? {formula} : {})}, mutation: true };
}
