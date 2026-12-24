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

import type { XlsxWorkbookSheetModel } from './spreadsheetTypes.js';
import type { OoxmlXmlElement, XlsxCellRangeReference, XlsxCellReference } from '@mokrew/document/opc/ooxml/index';
import { readXlsxPartTree, writeXlsxPartTree } from '../opc/partTrees.js';
import { firstOoxmlElement, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { parseXlsxCellReference, parseXlsxCellRangeReference } from './cellReference.js';
import { tokenizeXlsxFormula } from './formulaLanguage.js';
import { relatedFormulaOwners, rewriteFormulaHost, visitFormulaElements } from './formulaHosts.js';

type Structured = Extract<import('./formulaLanguage.js').FormulaExpression,{kind:'structured'}>;
type Transform = (node:Structured)=>string|undefined;
type Workbook = ReturnType<typeof import('./workbookModel.js').parseXlsxWorkbookModel>;
type WorksheetTable = import('./table.js').WorksheetTable;
type Column = {name:string; calculatedColumnFormula?:WorksheetTable['columns'][number]['calculatedColumnFormula'];
    totalsRowFormula?:WorksheetTable['columns'][number]['totalsRowFormula']};

export function escapeColumn(value: string) {
    return value.replace(/[\[\]#'@]/gu, character => "'"+character);
}


const sectionNames:Record<string,string> = { all:'#All',data:'#Data',headers:'#Headers',totals:'#Totals',thisRow:'#This Row' };
const fold = (text: string) => text.toLocaleLowerCase('und');
function renameSelector(node: Structured,renames: Map<string, string>,name: string | undefined) {
    const selector = node.selector;
    const prefix = node.table && name ? name : node.table;
    const matches = (value: string | undefined) => value && renames.has(fold(value));
    if (!matches(selector.firstColumn) && !matches(selector.lastColumn)) return prefix!==node.table ? prefix+node.raw : undefined;
    const column = (value: string) => '['+escapeColumn(renames.get(fold(value)) ?? value)+']';
    const sections = selector.sections.map((key)=>'['+sectionNames[key]+']');
    if(!selector.firstColumn) return;
    const first = column(selector.firstColumn);
    const bounds = selector.lastColumn ? first+':'+column(selector.lastColumn) : first;
    return (prefix ?? '') + (sections.length || selector.lastColumn ? '['+[...sections,bounds].join(',')+']' : first);
}
function rewriteStructured(source: string, table: WorksheetTable, implicit: boolean, transform: Transform) {
    let tokens: ReturnType<typeof tokenizeXlsxFormula>;
    try { tokens=tokenizeXlsxFormula(source); }
    catch (error) {
        if (source.toLocaleLowerCase('und').includes(fold(table.name)+'[')) throw error;
        return source;
    }
    const changes: { start: number; end: number; replacement: string; }[]=[];
    for (const [index,token] of tokens.entries()) {
        if (token.type!=='structured'||!token.selector) continue;
        const previous=tokens[index-1];
        const authored=previous?.type==='identifier' && previous.end===token.start ? previous : undefined;
        const qualified=tokens[index-(authored ? 2 : 1)];
        if (qualified?.type==='sheet' && qualified.scope?.workbook!==undefined) continue;
        if (authored ? ![fold(table.name),fold(table.displayName)].includes(fold(authored.value)) : !implicit) continue;
        const node:Structured={kind:'structured',...(authored ? {table:authored.value} : {}),selector:token.selector,raw:token.value};
        const replacement=transform(node);
        if (replacement!==undefined) changes.push({start:authored?.start ?? token.start,end:token.end,replacement});
    }
    for (const {start,end,replacement} of changes.reverse()) source=source.slice(0,start)+replacement+source.slice(end);
    return source;
}
export function rewriteWorkbookTables(entries: Map<string, Uint8Array>,workbook: Workbook,sheet: XlsxWorkbookSheetModel,table: WorksheetTable,range: XlsxCellRangeReference,handler: (sheet:XlsxWorkbookSheetModel,cell:XlsxCellReference|undefined)=>Transform) {
    const within=(cell: XlsxCellReference | undefined)=>!!cell && cell.row>=range.start.row && cell.row<=range.end.row
        && cell.column>=range.start.column && cell.column<=range.end.column;
    const owners=new Map(workbook.sheets.map((entry)=>[entry.partPath,entry.name]));
    const related=relatedFormulaOwners(entries,owners);
    for (const [part,name] of [[workbook.partPath,undefined] as const,...owners,...related]) {
        // The edited table itself is written by updateTableColumns. Visiting it
        // here would apply a swap twice. Other formulas can depend on this table
        // in charts, validation, conditional formatting and peer tables.
        if (part===table.partPath || !entries.has(part)) continue;
        const entry=workbook.sheets.find((item: XlsxWorkbookSheetModel)=>item.name===name);
        const doc=readXlsxPartTree(entries,part);
        const cells=new WeakMap<OoxmlXmlElement,XlsxCellReference>();
        let changed=false;
        visitFormulaElements(doc,element=>{
            if (element.name.localName==='c' && owners.has(part)) {
                const formula=firstOoxmlElement(element,element.name.namespaceUri,'f');
                const ref=getOoxmlAttribute(element,undefined,'r');
                if (formula && ref) cells.set(formula,parseXlsxCellReference(ref));
                return;
            }
            changed=rewriteFormulaHost(element,source=>{
                if(!source.includes('['))return source;
                const cell=cells.get(element);
                const index=element.name.localName==='definedName' ? getOoxmlAttribute(element,undefined,'localSheetId') : undefined;
                const owner=index===undefined ? entry : workbook.sheets[Number(index)];
                return rewriteStructured(source,table,owner?.id===sheet.id && within(cell),handler(owner ?? sheet,cell));
            }) || changed;
        });
        if (changed) writeXlsxPartTree(entries,part,doc);
    }
}

// Rewrite all selectors in one pass. Sequential string replacements would
// corrupt swapped column names, quoted strings and qualified external names.
export function rewriteTableNames(entries: Map<string, Uint8Array>,workbook: Workbook,sheet: XlsxWorkbookSheetModel,table: WorksheetTable,name: string,columns: Column[]) {
    const renames = new Map<string,string>();
    for (const [index,column] of columns.entries()) {
        const old = table.columns[index]?.name;
        if (old && old!==column.name) renames.set(fold(old),column.name);
    }
    if (name===table.name && !renames.size) return false;
    const transform = (node: Structured)=>renameSelector(node,renames,name!==table.name ? name : undefined);
    for (const column of columns) {
        for (const field of ['calculatedColumnFormula','totalsRowFormula'] as const) {
            const formula = column[field];
            if (formula) column[field]={...formula,text:rewriteStructured(formula.text,table,true,transform)};
        }
    }
    rewriteWorkbookTables(entries,workbook,sheet,table,parseXlsxCellRangeReference(table.range),()=>transform);
    return true;
}
