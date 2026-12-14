// @ts-nocheck
import { groupedFormulas } from '../ast/gridIndex.js';
import { formatXlsxCellReference, parseXlsxCellReference } from './cellReference.js';
import { parseXlsxFormula, serializeXlsxFormula, xlsxStoredFormulaText } from './formulaLanguage.js';
import { dynamicXlsxFunctions } from './formulaDynamicArrays.js';
import { xlsxRangeMoveBounds } from './rangeMove.js';

const arrayNamespaces = new Set(['FILTER','SORT']);
const localArrays = new Set(['GROUPBY','PIVOTBY','TRIMRANGE','REPTARRAY','REGEXP','SHEETSNAME']);
const lambdaArrayFunctions = new Set(['MAP','BYROW','BYCOL','SCAN']);

export function prepareXlsxSpillCommand(ast, command) {
    const sheet = identifier => ast.workbook.sheets.find(({id,name}) => id === identifier || name === identifier);
    const inspect = (identifier, first, size = { rows:1, cols:1 }) => {
        const model = ast.worksheets.get(sheet(identifier)?.id);
        if (!model) return undefined;
        const anchors = groupedFormulas(model.cells).filter(cell => cell.formula?.kind === 'dynamicArray');
        if (!anchors.length) return undefined;
        const start = parseXlsxCellReference(first);
        const end = { row: start.row + size.rows - 1, column: start.column + size.cols - 1 };
        for (const own of anchors) {
            const range = own.formula.range;
            const top = Math.max(range.start.row,start.row);
            const left = Math.max(range.start.column,start.column);
            const bottom = Math.min(range.end.row,end.row);
            const right = Math.min(range.end.column,end.column);
            if (top > bottom || left > right) continue;
            if (top !== bottom || left !== right || range.start.row !== top || range.start.column !== left) {
                throw new Error(`XLSX spill range ${range.reference} can only be edited at ${own.reference}`);
            }
            return own;
        }
        return undefined;
    };
    if (command.kind === 'sheet.setRange' && Array.isArray(command.values) && command.values.length && command.values[0]?.length) {
        const touched = inspect(command.sheet,command.startCell,{ rows:command.values.length, cols:command.values[0].length });
        if (touched) throw new Error(`XLSX spill anchor ${touched.reference} must be edited individually`);
    } else if (command.kind === 'sheet.moveRange' || command.kind === 'sheet.copyRange') {
        const {sourceSheetId,destinationSheetId,source,destination,height,width,axis} = xlsxRangeMoveBounds(command);
        if (sourceSheetId === destinationSheetId && source.start.row === destination.start.row && source.start.column === destination.start.column) {
            return {command};
        }
        if (axis && ['formats','validation','column-widths'].includes(command.paste)) return {command};
        const area = {rows:height,cols:width};
        const target = inspect(destinationSheetId,formatXlsxCellReference(destination.start),area);
        if (target) throw new Error(`XLSX spill anchor ${target.reference} must be edited individually`);
        const original = command.paste==='values' ? undefined : inspect(sourceSheetId,formatXlsxCellReference(source.start),area);
        if (original) throw new Error(`XLSX spill range ${original.formula.range.reference} contains a dynamic array. Copy its results with Values only.`);
    } else if (command.kind === 'sheet.moveCell' || command.kind === 'sheet.copyCell' && ['all','formulas','values',undefined].includes(command.paste)) {
        const touched = inspect(command.destinationSheetId,command.destinationCell);
        if (touched) {
            throw new Error(`XLSX spill anchor ${touched.reference} must be edited individually`);
        }
        if (command.kind === 'sheet.moveCell' && inspect(command.sourceSheetId,command.sourceCell)) {
            throw new Error(`XLSX spill anchor ${command.sourceCell} must be edited individually`);
        }
    } else if (['sheet.setSharedString','sheet.setRichValue','sheet.insertCellImage'].includes(command.kind)) {
        const touched = inspect(command.sheetId,command.cell);
        if (touched) throw new Error(`XLSX spill anchor ${touched.reference} must be edited individually`);
    }
    if (command.kind !== 'sheet.setCell' && command.kind !== 'sheet.setTypedCell') return {command};
    const source = sheet(command.sheetId ?? command.sheet);
    if (!source) return {command};
    const survivor = inspect(source.id,command.cell);
    let formula = command.formula;
    if (formula?.kind === 'normal') {
        let tree;
        try {
            tree = parseXlsxFormula(formula.text);
            while (tree.kind === 'group') tree = tree.expression;
        } catch { /* The formula editor reports the syntax after preserving authored text. */ }
        if (tree?.kind === 'call' && localArrays.has(tree.name)) {
            const reference = formatXlsxCellReference(parseXlsxCellReference(command.cell));
            formula = { kind:'dynamicArray', text:xlsxStoredFormulaText(formula.text), range:survivor?.formula.range.reference ?? reference };
        } else if (tree?.kind === 'call' && (tree.name === 'RTD' || dynamicXlsxFunctions.has(tree.name) || lambdaArrayFunctions.has(tree.name))) {
            const reference = formatXlsxCellReference(parseXlsxCellReference(command.cell));
            const namespace = arrayNamespaces.has(tree.name) ? '_xlfn._xlws.' : '_xlfn.';
            formula = { kind: 'dynamicArray', text: tree.namespace || tree.name === 'RTD' ? formula.text : serializeXlsxFormula({ ...tree, namespace }),
                range: survivor?.formula.range.reference ?? reference };
        }
    }
    if (formula?.kind==='normal') {
        const text=xlsxStoredFormulaText(formula.text);
        if (text!==formula.text) {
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
