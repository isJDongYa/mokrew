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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import { isList } from './array.js';
import type { XlsxWorksheetCellModel, XlsxWorksheetModel } from './spreadsheetTypes.js';
import type { XlsxCellRangeReference } from '@mokrew/document/opc/ooxml/index';
import { escapeColumn, rewriteWorkbookTables } from './tableReferenceEditor.js';
import { formatXlsxCellReference, parseXlsxCellRangeReference } from './cellReference.js';
import { parseXlsxFormula } from './formulaLanguage.js';
import { createXlsxReferenceContext, resolveXlsxReference } from './formulaAreas.js';
import { translateXlsxFormulaA1References } from './formulaReferences.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { applyXlsxAddTableEdit, applyXlsxUpdateTableEdit, applyXlsxDeleteTableEdit } from './tableEditor.js';
import { applyXlsxNativeReportCellWrites } from './analysisReportEditor.js';
import { preserveTableAppearance } from './tableStyleConversion.js';
import { invalidateXlsxCalculationChain } from './calculationChain.js';

type WorksheetTable = import('./table.js').WorksheetTable;
type TableAction = {
    kind?:string;
    sheetId?:string; tableId?:string; action?:string; range?:string; name?:string; header?:boolean;
    columns?:readonly string[]; filter?:boolean; styleName?:string; show?:boolean; clearLabels?:boolean;
    lastColumn?:boolean; label?:string; column?:number; function?:string; formula?:string;
};
type TableWrite = {cell:string;content:ReturnType<typeof inline> | typeof blank;formula?:ReturnType<typeof formula>};

const hasValue = (content:{kind:string}) => content.kind!=='blank';
const maximumTableCells = 50_000;
const totalsFunctions = new Map([['sum',109],['average',101],['min',105],['max',104],['count',103],
    ['countNums',102],['stdDev',107],['var',110]]);
const inline = (text: string) => ({kind:'inlineString',value:{kind:'plain',text}} as const);
const blank = {kind:'blank'} as const;
const formula = (text: string) => ({kind:'normal',text} as const);

export function applyXlsxStructuredTableCommand(entries: Map<string, Uint8Array>, edit: TableAction) {
    const workbook = parseXlsxWorkbookModel(entries);
    const sheet = workbook.sheets.find(item => item.id === edit.sheetId && item.kind === 'worksheet');
    if (!sheet) throw new Error('找不到可编辑的工作表');
    const model = parseXlsxWorksheetModel(entries,sheet.id);
    const byCell = new Map(model.cells.map(cell => [cell.reference,cell]));
    const table = model.tables.find(item => item.id === edit.tableId);
    const writes: TableWrite[] = [];
    let calculatedBody: {column:number;first:number;last:number} | undefined;
    const rangeAt = (row: number, column: number, lastRow: number, lastColumn: number) =>
        parseXlsxCellRangeReference(address(row,column) + ':' + address(lastRow,lastColumn));
    const writeHeaders = (range: XlsxCellRangeReference,names: string[]) => {
        for (const [index,name] of names.entries()) writes.push({
            cell:address(range.start.row,range.start.column+index),content:inline(name),
        });
    };
    if (edit.action === 'create') {
        const range = parseXlsxCellRangeReference(edit.range ?? '');
        validateGeometry(range);
        assertUnmergedTable(model,range);
        const header = edit.header !== false;
        const names = tableNames(model,range,header,edit.columns);
        applyXlsxAddTableEdit(entries,{sheetId:sheet.id,range:range.reference,...optionalField('name', edit.name),columns:names,
            headerRowCount:header ? 1 : 0,autoFilter:header&&edit.filter!==false,
            style:{ name:edit.styleName??'TableStyleMedium2',showRowStripes:true }});
        if (header) writeHeaders(range,names);
    } else {
        if (!table) throw new Error('找不到选区中的表格');
        const original = parseXlsxCellRangeReference(table.range);
        validateGeometry(original);
        const update = (fields: Partial<Parameters<typeof applyXlsxUpdateTableEdit>[1]>) => applyXlsxUpdateTableEdit(entries,{sheetId:sheet.id,tableId:table.id,...fields});
        if (table.totalsRowCount>1 || table.headerRowCount>1)
            throw new Error('包含多行标题或多行汇总的表格不支持此编辑。');
        if (edit.action === 'resize') {
            const range = parseXlsxCellRangeReference(edit.range ?? '');
            validateGeometry(range);
            assertUnmergedTable(model,range);
            if (range.start.row!==original.start.row || range.start.column>original.end.column
              || range.end.column<original.start.column || range.end.row-range.start.row<table.headerRowCount+table.totalsRowCount)
                throw new Error('调整表格范围时，请保留标题行、至少一行数据以及和原表重叠的区域。');
            const shift=range.start.column-original.start.column;
            const width=range.end.column-range.start.column+1;
            const aligned=Array.from({length:width},(_,i)=>table.columns[i+shift]);
            if (shift) {
                if (table.connectionId!=null || table.columns.some((c)=>c.xmlColumn || c.queryTableFieldId!=null))
                    throw new Error('不能移动已绑定数据源的表格左边界。');
                const lost=table.columns.filter((_: unknown,i: number)=>i<shift||i>=shift+width);
                if(lost.some((c)=>c.calculatedColumnFormula||c.totalsRowFormula)||table.totalsRowCount)
                    throw new Error('请先保留计算列并关闭汇总行，再移动左边界。');
                if(lost.length) {
                    const keys=new Set(lost.map((c)=>c.name.toLocaleLowerCase('und')));
                    rewriteWorkbookTables(entries,workbook,sheet,table,original,()=>({selector})=>{
                        if([selector.firstColumn,selector.lastColumn].some(n=>n&&keys.has(n.toLocaleLowerCase('und'))))
                            throw new Error('删除的列仍由结构化公式引用。');
                        return undefined;
                    });
                }
                if (table.headerRowCount) for (const [i,column] of table.columns.entries()) {
                    if(i>=shift && i<shift+width)continue;
                    const cell=address(original.start.row,original.start.column+i);
                    const prior=byCell.get(cell);
                    if (prior?.formula || prior?.metadata || model.cellPresentations.get(cell)?.displayValue!==column.name)
                        throw new Error('表头内容已更改，请先核对列名。');
                    writes.push({cell,content:blank});
                }
            }
            const names = tableNames(model,range,table.headerRowCount !== 0,undefined,aligned);
            if (table.totalsRowCount && range.end.row !== original.end.row) {
                assertFreeRow(byCell,range.end.row,range.start.column,range.end.column);
                for (let column=original.start.column;column<=original.end.column;column++) {
                    writes.push({cell:address(original.end.row,column),content:blank});
                }
                writeTotals(writes,range,table.name,names,table.columns);
            }
            // Fill the new body only. Existing values in newly included cells
            // are explicit overrides and must survive an expansion.
            const first=original.start.row+table.headerRowCount;
            const last=original.end.row-table.totalsRowCount;
            for (const [index,column] of aligned.entries()) {
                const template=column?.calculatedColumnFormula;
                if (!template || range.end.row<=original.end.row) continue;
                if (template.array) throw new Error('不能自动延伸数组计算列。');
                for (let row=last+1;row<=range.end.row-table.totalsRowCount;row++) {
                    const cell=address(row,range.start.column+index), previous=byCell.get(cell);
                    if (row>original.end.row && (previous?.formula || previous?.content && hasValue(previous.content))) continue;
                    writes.push({cell,content:blank,formula:formula(translateXlsxFormulaA1References(template.text,row-first,0))});
                }
            }
            applyXlsxUpdateTableEdit(entries,{sheetId:sheet.id,tableId:table.id,range:range.reference,columns:names},true);
            if (table.headerRowCount) for(const [i,name] of names.entries()) {
                if (aligned[i])continue;
                const cell=address(range.start.row,range.start.column+i);
                const prior=byCell.get(cell);
                if(prior?.formula||prior?.metadata)throw new Error('请先确认新增列的表头内容。');
                if(prior?.content && hasValue(prior.content)) {
                    if(model.cellPresentations.get(cell)?.displayValue!==name)
                        throw new Error('新增列的表头与已有列重名或包含多余空格，请先修改。');
                    continue;
                }
                writes.push({cell,content:inline(name)});
            }
        } else if (edit.action === 'header') {
            const shown = table.headerRowCount !== 0;
            if (shown === edit.show) return;
            const row = original.start.row + (shown ? table.headerRowCount : -1);
            // Legacy callers can retain original cells above the table. Reuse only
            // matching labels. An edited row or a formula still blocks expansion.
            const reuse=!shown&&row>0&&table.columns.every((column,index: number)=>{
                const ref=address(row,original.start.column+index);
                return !byCell.get(ref)?.formula&&model.cellPresentations.get(ref)?.displayValue===column.name;
            });
            if (!shown&&!reuse) assertFreeRow(byCell,row,original.start.column,original.end.column);
            const range = rangeAt(row,original.start.column,original.end.row,original.end.column);
            validateGeometry(range);
            update({range:range.reference,headerRowCount:shown ? 0 : 1,autoFilter:!shown});
            if (!shown&&!reuse) writeHeaders(range,table.columns.map((column) => column.name));
            if(shown&&edit.clearLabels===true) {
                // Keep title text in tableColumns. Never erase unrelated header data.
                for (const [index,column] of table.columns.entries()) {
                    const cell=address(original.start.row,original.start.column+index);
                    const prior=byCell.get(cell);
                    if (prior?.formula||prior?.metadata||model.cellPresentations.get(cell)?.displayValue!==column.name)
                        throw Error('表头内容已更改，请先核对列名。');
                    writes.push({cell,content:blank});
                }
            }
        } else if (edit.action === 'totals') {
            if (Boolean(table.totalsRowCount) === edit.show) return;
            const row = original.end.row + (edit.show ? 1 : -table.totalsRowCount);
            const range = rangeAt(original.start.row,original.start.column,row,original.end.column);
            validateGeometry(range);
            if (edit.show) {
                assertFreeRow(byCell,row,original.start.column,original.end.column);
                const columns = table.columns.map((item,index: number) => ({...item,
                    ...(edit.lastColumn===true&&(item.totalsRowLabel||item.totalsRowFormula||item.totalsRowFunction&&item.totalsRowFunction!=='none') ? {}
                       :index===0 ? {totalsRowLabel:item.totalsRowLabel || edit.label || 'Total'}
                       :edit.lastColumn===true&&index!==table.columns.length-1 ? {}
                       :selectedNumericColumn(model,original,index,table) ? {
                        totalsRowFunction:item.totalsRowFunction && item.totalsRowFunction !== 'none' ? item.totalsRowFunction : 'sum',
                    } : index===table.columns.length-1 && !item.totalsRowLabel && !item.totalsRowFormula ?
                        {totalsRowFunction:item.totalsRowFunction && item.totalsRowFunction !== 'none' ? item.totalsRowFunction : 'count'} : {}),
                }));
                update({range:range.reference,totalsRowCount:1,totalsRowShown:true,columns});
                writeTotals(writes,range,table.name,columns.map((item) => item.name),columns);
            } else {
                update({range:range.reference,totalsRowCount:0,totalsRowShown:false});
                for (let column=original.start.column;column<=original.end.column;column++) {
                    writes.push({cell:address(original.end.row,column),content:blank});
                }
            }
        } else if (edit.action==='total-function') {
            const index=Number(edit.column),name=edit.function;
            assertColumn(table,index);
            if (table.totalsRowCount!==1 || name!=='none' && (name===undefined || !totalsFunctions.has(name))) {
                throw new Error('请选择可用的汇总行函数。');
            }
            const columns=table.columns.map((item,current: number)=>current===index ? {...item,totalsRowFunction:name,
                totalsRowLabel:null,totalsRowFormula:null} : item);
            update({columns});
            const result = totalsFunctions.get(name);
            writes.push({cell:address(original.end.row,original.start.column+index),content:blank,...(result
                ? {formula:formula('SUBTOTAL('+result+','+table.name+'['+escapeColumn(itemAt(columns, index).name)+'])')} : {})});
        } else if (edit.action === 'rename-column') {
            const index = Number(edit.column);
            assertColumn(table,index);
            const oldName=itemAt(table.columns, index).name;
            const nextName=String(edit.name ?? '').trim();
            if (oldName===nextName) return;
            const columns = table.columns.map((item,current: number) => current===index ? {...item,name:nextName} : item);
            update({columns});
            if (table.headerRowCount) writes.push({cell:address(original.start.row,original.start.column+index),content:inline(nextName)});
        } else if (edit.action === 'convert') {
            const sheets=workbook.sheets.filter(item => item.kind==='worksheet').map(item => ({sheet:item,model:parseXlsxWorksheetModel(entries,item.id)}));
            const context=createXlsxReferenceContext(workbook,sheets);
            rewriteWorkbookTables(entries,workbook,sheet,table,original,(sourceSheet,cell)=> (node: Extract<import('./formulaLanguage.js').FormulaExpression,{kind:'structured'}>) => {
                const item=sheets.find(value=>value.sheet.id===sourceSheet.id);
                if (!item) throw new Error('Missing XLSX table source worksheet');
                const bounds=resolveXlsxReference(node,item,cell,context);
                if (!isList(bounds) || bounds.length!==1) throw new Error('无法展开结构化引用 '+node.raw);
                const {left,right,top,bottom}=itemAt(bounds, 0);
                const absolute=(row: number,column: number)=>address(row,column).replace(/^(\D+)(\d+)$/u,'$$$1$$$2');
                const a=absolute(top,left);
                const b=absolute(bottom,right);
                return "'"+sheet.name.replaceAll("'","''")+"'!"+a+(a===b ? '' : ':'+b);
            });
            applyXlsxDeleteTableEdit(entries,{sheetId:sheet.id,tableId:table.id});
            preserveTableAppearance(entries,sheet,model,table,original);
        } else if (edit.action === 'column-formula') {
            const column = Number(edit.column);
            assertColumn(table,column);
            const expression = String(edit.formula ?? '').trim().replace(/^=/u,'');
            if (!expression) throw new Error('请输入计算列公式');
            parseXlsxFormula(expression);
            const columns = table.columns.map((item,index: number) => index === column ?
                {...item,calculatedColumnFormula:{text:expression,array:false}} : item);
            update({columns});
            const first = original.start.row + table.headerRowCount;
            const last = original.end.row - table.totalsRowCount;
            calculatedBody = {column:original.start.column+column, first, last};
            for (let row=first;row<=last;row++) {
                writes.push({cell:address(row,calculatedBody.column),content:blank,
                    formula:formula(translateXlsxFormulaA1References(expression,row-first,0))});
            }
        } else {
            throw new Error('未知表格命令');
        }
    }
    if (writes.some(({cell}) => {
        const previous=byCell.get(cell);
        if (previous?.formulaMembership || previous?.metadata) return true;
        const old=previous?.formula;
        if (!old || old.kind==='normal') return false;
        // A column formula overwrites every data row, including filtered rows.
        // Check the resolved shared range even when its members have gaps.
        if (old.kind!=='shared' || !calculatedBody || !old.range) return true;
        const {column,first,last}=calculatedBody;
        return old.range.start.column!==column || old.range.end.column!==column
            || old.range.start.row<first || old.range.end.row>last;
    })) throw new Error('表格操作与已有公式组或单元格元数据冲突。');
    if (writes.length) applyXlsxNativeReportCellWrites(entries,{sheetId:sheet.id,writes});
    invalidateXlsxCalculationChain(entries);
}

function address(row: number,column: number) {
    return formatXlsxCellReference({row,column});
}
function validateGeometry(range: XlsxCellRangeReference) {
    const cells=(range.end.row-range.start.row+1)*(range.end.column-range.start.column+1);
    if (cells>maximumTableCells) throw new Error('表格操作范围超过可编辑上限。');
}
function assertUnmergedTable(model: XlsxWorksheetModel,range: XlsxCellRangeReference) {
    const merge = model.mergedRanges.find(({reference})=>{
        const merged = parseXlsxCellRangeReference(reference);
        return merged.start.row<=range.end.row && merged.end.row>=range.start.row
            && merged.start.column<=range.end.column && merged.end.column>=range.start.column;
    });
    if (merge) throw new Error(`表格范围与合并单元格 ${merge.reference} 相交。`);
}
function tableNames(model: XlsxWorksheetModel,range: XlsxCellRangeReference,headers: boolean,provided: readonly string[] | undefined,existing: readonly ({name:string}|undefined)[]=[]) {
    const width=range.end.column-range.start.column+1;
    if (provided && (!isList(provided) || provided.length !== width)) throw new Error('输入的列名数量须与表格列数一致。');
    const used=new Set<string>();
    return Array.from({length:width},(_,index) => {
        const inherited=existing[index]?.name;
        const text=headers ? model.cellPresentations.get(address(range.start.row,range.start.column+index))?.displayValue : undefined;
        const raw=String(provided?.[index] ?? inherited ?? text ?? '').trim();
        const base=raw || 'Column' + String(index+1);
        let name=base;
        for (let suffix=2;used.has(name.toLocaleLowerCase('und'));suffix++) name=base+' '+suffix;
        used.add(name.toLocaleLowerCase('und'));
        return name;
    });
}
function assertFreeRow(byCell: Map<string, XlsxWorksheetCellModel>,row: number,first: number,last: number) {
    for (let column=first;column<=last;column++) {
        const reference=address(row,column);
        const previous=byCell.get(reference);
        if (previous?.content || previous?.formula || previous?.metadata) throw new Error('表格专用行需要空白区域：'+reference);
    }
}
function assertColumn(table: WorksheetTable,index: number) {
    if (!Number.isInteger(index) || index<0 || index>=table.columns.length) throw new Error('找不到表格列');
}
function selectedNumericColumn(model: XlsxWorksheetModel,range: XlsxCellRangeReference,index: number,table: WorksheetTable) {
    return model.cells.some(cell => cell.column===range.start.column+index && cell.row>=range.start.row+table.headerRowCount
        && cell.row<=range.end.row-table.totalsRowCount && cell.content?.kind==='number');
}
function writeTotals(writes: TableWrite[],range: XlsxCellRangeReference,table: string,names: string[],columns: WorksheetTable['columns']) {
    for (const [index,name] of names.entries()) {
        const item=columns[index];
        const cell=address(range.end.row,range.start.column+index);
        const operation=item && totalsFunctions.get(item.totalsRowFunction);
        const expression=item?.totalsRowFormula?.text ?? (operation ? 'SUBTOTAL('+operation+','+table+'['+escapeColumn(name)+'])' : undefined);
        writes.push({cell,content:item?.totalsRowLabel ? inline(item.totalsRowLabel) : blank,...(expression ? {formula:formula(expression)} : {})});
    }
}
