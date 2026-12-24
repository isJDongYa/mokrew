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
import type { SpreadsheetSnapshot, XlsxCellPasteKind, XlsxMoveCellEdit, XlsxTypedCellContentEdit } from './spreadsheetTypes.js';
import type { SourceCommand } from './commandProtocol.js';
import { isList } from './array.js';
import { cellFormulaBar } from './formulaPresentation.js';
import { storedCellFormula } from '../compatibility/formulaEntry.js';
import { cellAt, groupedFormulas } from '../ast/gridIndex.js';
import { formatXlsxCellReference, parseXlsxCellReference } from './cellReference.js';
import { parseXlsxFormula } from './formulaLanguage.js';
import { authoredArrayResult, scalarFormulaContext } from './formulaResult.js';
import { xlsxRangeMoveBounds } from './rangeMove.js';

type CellWrite = SourceCommand<'sheet.setCell'|'sheet.setTypedCell'>;
export type SpillCommand =
    | CellWrite
    | SourceCommand<'sheet.setRange'>
    | ({kind:'sheet.moveCell'|'sheet.copyCell'; paste?:XlsxCellPasteKind} & XlsxMoveCellEdit)
    | {kind:'sheet.moveRange'|'sheet.copyRange'; range:string; sourceSheetId:string; destinationSheetId:string;
        destinationCell:string; paste?:XlsxCellPasteKind|'column-widths'|'comments'}
    | {kind:'sheet.setSharedString'|'sheet.setRichValue'|'sheet.insertCellImage'; sheetId:string; cell:string};

const spillKinds = new Set<string>([
    'sheet.setCell','sheet.setTypedCell','sheet.setRange','sheet.moveCell','sheet.copyCell',
    'sheet.moveRange','sheet.copyRange','sheet.setSharedString','sheet.setRichValue','sheet.insertCellImage',
] satisfies SpillCommand['kind'][]);

export function handlesSpillCommand(kind:string):kind is SpillCommand['kind'] {
    return spillKinds.has(kind);
}

export function prepareXlsxSpillCommand<T extends SpillCommand>(ast: SpreadsheetSnapshot, command: T):
    {command:T|CellWrite;mutation?:true;confirmed?:true} {
    const sheet = (identifier: string) => ast.workbook.sheets.find(({id,name}) => id === identifier || name === identifier);
    const inspect = (identifier: string, first: string, size = { rows:1, cols:1 }) => {
        const source = sheet(identifier);
        const model = source && ast.worksheets.get(source.id);
        if (!model) return undefined;
        const anchors = groupedFormulas(model.cells).flatMap(({reference,formula}) =>
            formula?.kind === 'dynamicArray' ? [{reference,formula}] : []);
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
                if (command.kind === 'sheet.moveRange')
                    throw new Error(`不能移动动态数组的溢出区域 ${range.reference}，请先编辑源单元格 ${own.reference}`);
                throw new Error(`XLSX spill range ${range.reference} can only be edited at ${own.reference}`);
            }
            return own;
        }
        return undefined;
    };
    if (command.kind === 'sheet.setRange' && isList(command.values) && command.values.length && command.values[0]?.length) {
        const touched = inspect(command.sheet,command.startCell,{ rows:command.values.length, cols:command.values[0].length });
        if (touched) throw new Error(`XLSX spill anchor ${touched.reference} must be edited individually`);
    } else if (command.kind === 'sheet.moveRange' || command.kind === 'sheet.copyRange') {
        const {sourceSheetId,destinationSheetId,source,destination,height,width,axis} = xlsxRangeMoveBounds(command);
        if (sourceSheetId === destinationSheetId && source.start.row === destination.start.row && source.start.column === destination.start.column) {
            return {command};
        }
        if (axis && command.paste && ['formats','validation','column-widths'].includes(command.paste)) return {command};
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
    } else if (command.kind === 'sheet.setSharedString' || command.kind === 'sheet.setRichValue' || command.kind === 'sheet.insertCellImage') {
        const touched = inspect(command.sheetId,command.cell);
        if (touched) throw new Error(`XLSX spill anchor ${touched.reference} must be edited individually`);
    }
    if (command.kind !== 'sheet.setCell' && command.kind !== 'sheet.setTypedCell') return {command};
    const source = sheet(command.kind === 'sheet.setTypedCell' ? command.sheetId : command.sheet);
    if (!source) return {command};
    const survivor = inspect(source.id,command.cell);
    let next: CellWrite = command;
    const original = command.formula;
    let formula = original;
    if (typeof formula?.text === 'string') {
        const model = ast.worksheets.get(source.id);
        const prior = model && cellAt(model.cells,parseXlsxCellReference(command.cell))?.formula;
        // Reconfirming the displayed intersection must preserve its storage spelling.
        const sameIntersection = prior?.kind === 'normal' && prior.text?.includes(':') && formula.text.includes('@') &&
            '=' + formula.text === cellFormulaBar(prior.text, prior.kind);
        const text = sameIntersection ? prior.text : storedCellFormula(formula.text, prior?.text);
        // Confirming just the active formula is not a cache write. A local
        // calculation might not be available to regenerate imported results.
        const entry = command.kind === 'sheet.setCell' && command.value === null && !command.richTextEdits &&
            formula.kind === 'normal' && Object.keys(formula).every(key => key === 'kind' || key === 'text');
        if (survivor && prior && entry && (formula.text === prior.text || text === prior.text)) return {command, confirmed:true};
        // A stored scalar can have the same expression as a new spill.
        // Reconfirming it must not adopt adjacent cells.
        if (formula.kind === 'normal' && !(prior?.kind === 'normal' && prior.text === text)) {
            let tree: ReturnType<typeof parseXlsxFormula> | undefined;
            try {
                tree = parseXlsxFormula(text);
            } catch { /* The formula editor reports the original syntax error. */ }
            // Only fresh, untyped entry may infer array evaluation from
            // operands. Imported, explicitly typed and cached cells retain their mode.
            if (tree && (authoredArrayResult(tree, !!survivor) || entry && scalarFormulaContext(tree).arrayEntry)) {
                const reference = formatXlsxCellReference(parseXlsxCellReference(command.cell));
                formula = { kind: 'dynamicArray', text, range: survivor?.formula.range.reference ?? reference };
            }
        }
        if (text!==original?.text) {
            formula={...formula,text};
            next={...command,formula};
        }
    }
    if (!survivor && formula?.kind !== 'dynamicArray') return {command:next};
    let content: XlsxTypedCellContentEdit;
    if (command.kind === 'sheet.setTypedCell') {
        content = command.content;
    } else {
        const raw = command.value;
        content = raw === null ? {kind:'blank'} : typeof raw === 'number' ? {kind:'number',value:raw}
            : typeof raw === 'boolean' ? {kind:'boolean',value:raw}
                : formula ? {kind:'formulaString',value:raw} : {kind:'inlineString',value:{kind:'plain',text:raw}};
    }
    if (survivor && formula?.kind === 'dynamicArray' && survivor.formula.range.reference !== formula.range) {
        // The calculator frees the previous spill using the original ownership rectangle.
        formula = { ...formula, range:survivor.formula.range.reference };
    }
    return { command:{kind:'sheet.setTypedCell',sheetId:source.id,cell:command.cell,content,
        ...(formula ? {formula} : {})}, mutation: true };
}
