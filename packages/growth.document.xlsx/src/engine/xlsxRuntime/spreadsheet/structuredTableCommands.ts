// @ts-nocheck
import { readXlsxPartTree, writeXlsxPartTree } from '../opc/partTrees.js';
import { firstOoxmlElement, getOoxmlAttribute, visitOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import { formatXlsxCellReference, parseXlsxCellRangeReference, parseXlsxCellReference } from './cellReference.js';
import { parseXlsxFormula, tokenizeXlsxFormula } from './formulaLanguage.js';
import { createXlsxReferenceContext, resolveXlsxReference } from './formulaAreas.js';
import { translateXlsxFormulaA1References } from './formulaReferences.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { applyXlsxAddTableEdit, applyXlsxUpdateTableEdit, applyXlsxDeleteTableEdit } from './tableEditor.js';
import { applyXlsxNativeReportCellWrites } from './analysisReportEditor.js';
import { invalidateXlsxCalculationChain } from './calculationChain.js';

const maximumTableCells = 50_000;
const totalsFunctions = new Map([['sum',109],['average',101],['min',105],['max',104],['count',103],
    ['countNums',102],['stdDev',107],['var',110]]);
const inline = text => ({kind:'inlineString',value:{kind:'plain',text}});
const blank = {kind:'blank'};
const formula = text => ({kind:'normal',text});

export function applyXlsxStructuredTableCommand(entries, edit) {
    const workbook = parseXlsxWorkbookModel(entries);
    const sheet = workbook.sheets.find(item => item.id === edit.sheetId && item.kind === 'worksheet');
    if (!sheet) throw new Error('找不到可编辑的工作表');
    const model = parseXlsxWorksheetModel(entries,sheet.id);
    const byCell = new Map(model.cells.map(cell => [cell.reference,cell]));
    const table = model.tables.find(item => item.id === edit.tableId);
    const writes = [];
    const rangeAt = (row, column, lastRow, lastColumn) =>
        parseXlsxCellRangeReference(address(row,column) + ':' + address(lastRow,lastColumn));
    const writeHeaders = (range,names) => {
        for (const [index,name] of names.entries()) writes.push({
            cell:address(range.start.row,range.start.column+index),content:inline(name),
        });
    };
    if (edit.action === 'create') {
        const range = parseXlsxCellRangeReference(edit.range);
        validateGeometry(range);
        assertUnmergedTable(model,range);
        const header = edit.header !== false;
        const names = tableNames(model,range,header,edit.columns);
        applyXlsxAddTableEdit(entries,{sheetId:sheet.id,range:range.reference,name:edit.name,columns:names,
            headerRowCount:header ? 1 : 0,autoFilter:header&&edit.filter!==false,
            style:{ name:edit.styleName??'TableStyleMedium2',showRowStripes:true }});
        if (header) writeHeaders(range,names);
    } else {
        if (!table) throw new Error('找不到选区中的表格');
        const original = parseXlsxCellRangeReference(table.range);
        validateGeometry(original);
        const update = fields => applyXlsxUpdateTableEdit(entries,{sheetId:sheet.id,tableId:table.id,...fields});
        if (edit.action === 'resize') {
            const range = parseXlsxCellRangeReference(edit.range);
            validateGeometry(range);
            assertUnmergedTable(model,range);
            if (range.startCell !== original.startCell) throw new Error('调整表格范围时，请保留原左上角单元格。');
            const names = tableNames(model,range,table.headerRowCount !== 0,undefined,table.columns);
            if (table.totalsRowShown && range.end.row !== original.end.row) {
                assertFreeRow(byCell,range.end.row,range.start.column,range.end.column);
                for (let column=original.start.column;column<=original.end.column;column++) {
                    writes.push({cell:address(original.end.row,column),content:blank});
                }
                writeTotals(writes,range,table.name,names,table.columns);
            }
            update({range:range.reference,columns:names});
            if (table.headerRowCount) writeHeaders(range,names);
        } else if (edit.action === 'header') {
            const shown = table.headerRowCount !== 0;
            if (shown === edit.show) return;
            const row = original.start.row + (shown ? table.headerRowCount : -1);
            // Hiding the header leaves the original cells above the table. Reuse only
            // matching labels. An edited row or a formula still blocks expansion.
            const reuse=!shown&&row>0&&table.columns.every((column,index)=>{
                const ref=address(row,original.start.column+index);
                return !byCell.get(ref)?.formula&&model.cellPresentations.get(ref)?.displayValue===column.name;
            });
            if (!shown&&!reuse) assertFreeRow(byCell,row,original.start.column,original.end.column);
            const range = rangeAt(row,original.start.column,original.end.row,original.end.column);
            validateGeometry(range);
            update({range:range.reference,headerRowCount:shown ? 0 : 1,autoFilter:!shown});
            if (!shown&&!reuse) writeHeaders(range,table.columns.map(column => column.name));
        } else if (edit.action === 'totals') {
            if (table.totalsRowShown === edit.show) return;
            const row = original.end.row + (edit.show ? 1 : -table.totalsRowCount);
            const range = rangeAt(original.start.row,original.start.column,row,original.end.column);
            validateGeometry(range);
            if (edit.show) {
                assertFreeRow(byCell,row,original.start.column,original.end.column);
                const columns = table.columns.map((item,index) => ({...item,
                    ...(index===0 ? {totalsRowLabel:item.totalsRowLabel || edit.label || 'Total'} : selectedNumericColumn(model,original,index,table) ? {
                        totalsRowFunction:item.totalsRowFunction && item.totalsRowFunction !== 'none' ? item.totalsRowFunction : 'sum',
                    } : index===table.columns.length-1 && !item.totalsRowLabel && !item.totalsRowFormula ?
                        {totalsRowFunction:item.totalsRowFunction && item.totalsRowFunction !== 'none' ? item.totalsRowFunction : 'count'} : {}),
                }));
                update({range:range.reference,totalsRowCount:1,totalsRowShown:true,columns});
                writeTotals(writes,range,table.name,columns.map(item => item.name),columns);
            } else {
                update({range:range.reference,totalsRowCount:0,totalsRowShown:false});
                for (let column=original.start.column;column<=original.end.column;column++) {
                    writes.push({cell:address(original.end.row,column),content:blank});
                }
            }
        } else if (edit.action==='total-function') {
            const index=Number(edit.column),name=edit.function;
            assertColumn(table,index);
            if (table.totalsRowCount!==1 || !table.totalsRowShown || name!=='none' && !totalsFunctions.has(name)) {
                throw new Error('请选择可用的汇总行函数。');
            }
            const columns=table.columns.map((item,current)=>current===index ? {...item,totalsRowFunction:name,
                totalsRowLabel:null,totalsRowFormula:null} : item);
            update({columns});
            const result = totalsFunctions.get(name);
            writes.push({cell:address(original.end.row,original.start.column+index),content:blank,...(result
                ? {formula:formula('SUBTOTAL('+result+','+table.name+'['+escapeColumn(columns[index].name)+'])')} : {})});
        } else if (edit.action === 'rename-column') {
            const index = Number(edit.column);
            assertColumn(table,index);
            const oldName=table.columns[index].name;
            const nextName=String(edit.name ?? '').trim();
            if (oldName===nextName) return;
            const rewrite = node => renameSelector(node,oldName,nextName);
            const columns = table.columns.map((item,current) => {
                const renamed = current===index ? {...item,name:nextName} : {...item};
                for (const name of ['calculatedColumnFormula','totalsRowFormula']) {
                    if (item[name]) renamed[name]={...item[name],
                        text:rewriteStructured(item[name].text,table,true,rewrite)};
                }
                return renamed;
            });
            rewriteWorkbookTables(entries,workbook,sheet,table,original,()=>rewrite);
            update({columns});
            if (table.headerRowCount) writes.push({cell:address(original.start.row,original.start.column+index),content:inline(nextName)});
        } else if (edit.action === 'convert') {
            const sheets=workbook.sheets.filter(item => item.kind==='worksheet').map(item => ({sheet:item,model:parseXlsxWorksheetModel(entries,item.id)}));
            const context=createXlsxReferenceContext(workbook,sheets);
            rewriteWorkbookTables(entries,workbook,sheet,table,original,(sourceSheet,cell)=> node => {
                const item=sheets.find(value=>value.sheet.id===sourceSheet.id);
                const bounds=resolveXlsxReference(node,item,cell,context);
                if (!Array.isArray(bounds) || bounds.length!==1) throw new Error('无法展开结构化引用 '+node.raw);
                const {left,right,top,bottom}=bounds[0];
                const absolute=(row,column)=>address(row,column).replace(/^(\D+)(\d+)$/u,'$$$1$$$2');
                const a=absolute(top,left);
                const b=absolute(bottom,right);
                return "'"+sheet.name.replaceAll("'","''")+"'!"+a+(a===b ? '' : ':'+b);
            });
            applyXlsxDeleteTableEdit(entries,{sheetId:sheet.id,tableId:table.id});
        } else if (edit.action === 'column-formula') {
            const column = Number(edit.column);
            assertColumn(table,column);
            const expression = String(edit.formula ?? '').trim().replace(/^=/u,'');
            if (!expression) throw new Error('请输入计算列公式');
            parseXlsxFormula(expression);
            const columns = table.columns.map((item,index) => index === column ?
                {...item,calculatedColumnFormula:{text:expression,array:false}} : item);
            update({columns});
            const first = original.start.row + table.headerRowCount;
            const last = original.end.row - table.totalsRowCount;
            for (let row=first;row<=last;row++) {
                writes.push({cell:address(row,original.start.column+column),content:blank,
                    formula:formula(translateXlsxFormulaA1References(expression,row-first,0))});
            }
        } else {
            throw new Error('未知表格命令');
        }
    }
    if (writes.some(({cell}) => {
        const previous=byCell.get(cell);
        return previous?.formulaMembership || previous?.formula && previous.formula.kind !== 'normal' || previous?.metadata;
    })) throw new Error('表格操作与已有公式组或单元格元数据冲突。');
    if (writes.length) applyXlsxNativeReportCellWrites(entries,{sheetId:sheet.id,writes});
    invalidateXlsxCalculationChain(entries);
}

function address(row,column) {
    return formatXlsxCellReference({row,column});
}
function validateGeometry(range) {
    const cells=(range.end.row-range.start.row+1)*(range.end.column-range.start.column+1);
    if (cells>maximumTableCells) throw new Error('表格操作范围超过可编辑上限。');
}
function assertUnmergedTable(model,range) {
    const merge = model.mergedRanges.find(({reference})=>{
        const merged = parseXlsxCellRangeReference(reference);
        return merged.start.row<=range.end.row && merged.end.row>=range.start.row
            && merged.start.column<=range.end.column && merged.end.column>=range.start.column;
    });
    if (merge) throw new Error(`表格范围与合并单元格 ${merge.reference} 相交。`);
}
function tableNames(model,range,headers,provided,existing=[]) {
    const width=range.end.column-range.start.column+1;
    if (provided && (!Array.isArray(provided) || provided.length !== width)) throw new Error('输入的列名数量须与表格列数一致。');
    const used=new Set();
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
function assertFreeRow(byCell,row,first,last) {
    for (let column=first;column<=last;column++) {
        const reference=address(row,column);
        const previous=byCell.get(reference);
        if (previous?.content || previous?.formula || previous?.metadata) throw new Error('表格专用行需要空白区域：'+reference);
    }
}
function assertColumn(table,index) {
    if (!Number.isInteger(index) || index<0 || index>=table.columns.length) throw new Error('找不到表格列');
}
function selectedNumericColumn(model,range,index,table) {
    return model.cells.some(cell => cell.column===range.start.column+index && cell.row>=range.start.row+table.headerRowCount
        && cell.row<=range.end.row-table.totalsRowCount && cell.content?.kind==='number');
}
function writeTotals(writes,range,table,names,columns) {
    for (const [index,name] of names.entries()) {
        const item=columns[index];
        const cell=address(range.end.row,range.start.column+index);
        const operation=totalsFunctions.get(item?.totalsRowFunction);
        const expression=item?.totalsRowFormula?.text ?? (operation ? 'SUBTOTAL('+operation+','+table+'['+escapeColumn(name)+'])' : undefined);
        writes.push({cell,content:item?.totalsRowLabel ? inline(item.totalsRowLabel) : blank,...(expression ? {formula:formula(expression)} : {})});
    }
}
function escapeColumn(value) {
    return value.replace(/[\[\]#'@]/gu, character => "'"+character);
}


const sectionNames = { all:'#All',data:'#Data',headers:'#Headers',totals:'#Totals',thisRow:'#This Row' };
const fold = text => text.toLocaleLowerCase('und');
function renameSelector(node,before,after) {
    const selector = node.selector;
    const previous = fold(before);
    const matches = value => value && fold(value) === previous;
    if (!matches(selector.firstColumn) && !matches(selector.lastColumn)) return;
    const column = value => '['+escapeColumn(matches(value) ? after : value)+']';
    const sections = selector.sections.map(key=>'['+sectionNames[key]+']');
    const first = column(selector.firstColumn);
    const bounds = selector.lastColumn ? first+':'+column(selector.lastColumn) : first;
    return (node.table ?? '') + (sections.length || selector.lastColumn ? '['+[...sections,bounds].join(',')+']' : first);
}
function rewriteStructured(source, table, implicit, transform) {
    let tokens;
    try { tokens=tokenizeXlsxFormula(source); }
    catch (error) {
        if (source.toLocaleLowerCase('und').includes(fold(table.name)+'[')) throw error;
        return source;
    }
    const changes=[];
    for (const [index,token] of tokens.entries()) {
        if (token.type!=='structured') continue;
        const previous=tokens[index-1];
        const authored=previous?.type==='identifier' && previous.end===token.start ? previous : undefined;
        const qualified=tokens[index-(authored ? 2 : 1)];
        if (qualified?.type==='sheet' && qualified.scope.workbook!==undefined) continue;
        if (authored ? ![fold(table.name),fold(table.displayName)].includes(fold(authored.value)) : !implicit) continue;
        const node={kind:'structured',...(authored ? {table:authored.value} : {}),selector:token.selector,raw:token.value};
        const replacement=transform(node);
        if (replacement!==undefined) changes.push({start:authored?.start ?? token.start,end:token.end,replacement});
    }
    for (const {start,end,replacement} of changes.reverse()) source=source.slice(0,start)+replacement+source.slice(end);
    return source;
}
function rewriteWorkbookTables(entries,workbook,sheet,table,range,handler) {
    const rewritePart=(part,rewriteElement)=>{
        const doc=readXlsxPartTree(entries, part);
        let changed=false;
        visitOoxmlElements(doc,element=>{
            const target=rewriteElement(element);
            if (!target) return;
            const [node,implicit,transform]=target;
            for (const child of node.children) {
                if (child.kind!=='text' && child.kind!=='cdata') continue;
                const next=rewriteStructured(child.value,table,implicit,transform);
                if (next!==child.value) { child.value=next;changed=true; }
            }
        });
        if (changed) writeXlsxPartTree(entries, part, doc);
    };
    const within=cell=>cell && cell.row>=range.start.row && cell.row<=range.end.row
        && cell.column>=range.start.column && cell.column<=range.end.column;
    for (const entry of workbook.sheets.filter(item=>item.kind==='worksheet')) {
        rewritePart(entry.partPath,element=>{
            if (element.name.localName!=='c') return;
            const formula=firstOoxmlElement(element,element.name.namespaceUri,'f');
            const ref=getOoxmlAttribute(element,undefined,'r');
            if (!formula || !ref) return;
            const cell=parseXlsxCellReference(ref);
            return [formula,entry.id===sheet.id && within(cell),handler(entry,cell)];
        });
        const model=parseXlsxWorksheetModel(entries,entry.id);
        for (const other of model.tables.filter(item=>item.id!==table.id)) {
            rewritePart(other.partPath,element=>['calculatedColumnFormula','totalsRowFormula'].includes(element.name.localName)
                ? [element,false,handler(entry)] : undefined);
        }
    }
    rewritePart(workbook.partPath,element=>{
        if (element.name.localName!=='definedName') return;
        const index=getOoxmlAttribute(element,undefined,'localSheetId');
        return [element,false,handler(index===undefined ? sheet : workbook.sheets[Number(index)] ?? sheet)];
    });
}
