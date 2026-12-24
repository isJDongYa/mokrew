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
import type { SpreadsheetSnapshot, SpreadsheetDataToolView, XlsxTypedCellContentEdit, ToolSheet } from './spreadsheetTypes.js';
import type { PivotCache, PivotCatalog, PivotTable } from './advancedData.js';
import type { XlsxPivotChartLink } from './pivotLinkedParts.js';
import type { CellContent } from './calculationTypes.js';
import type { ReportCell } from './gridEdits.js';
import type { OoxmlXmlAttribute, OoxmlXmlElement, XlsxCellRangeReference } from '@mokrew/document/opc/ooxml/index';
import { childOoxmlElements,findOoxmlElements,firstOoxmlElement,ooxmlElement,ooxmlName,setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { readXlsxPartTree,writeXlsxPartTree } from '../opc/partTrees.js';
import { applyXlsxNativeReportCellWrites } from './analysisReportEditor.js';
import { assertPivotWrites, pivotLocked } from '../ast/protectionView.js';
import { formatXlsxCellReference,MAX_XLSX_ROW,parseXlsxCellRangeReference } from './cellReference.js';
import { invalidateXlsxCalculationChain } from './calculationChain.js';
import { isPivotAggregation, pivotDuplicateCount } from './pivotCalculationSettings.js';
import { evaluateNumericAggregate } from './formulaCalculation.js';

import { unsupportedRefresh } from './pivotVersionSettings.js';
import { refreshChartCaches } from './spreadsheetDrawingEditor.js';

type PivotCatalogView = {pivotCacheDefinitions?: PivotCatalog['pivotCacheDefinitions']};
type CacheField = PivotCache['fields'][number];
type CacheRecord = NonNullable<PivotCache['records']>['rows'][number];
type CacheValue = CacheField['sharedItems'][number];
type PivotDataField = PivotTable['dataFields'][number];
type SubtotalEntry = NonNullable<PivotTable['subtotalExtensions']>[number]['subtotals'][number];
type FailureValue = Readonly<{kind:'error';code:string}>;
type AggregateValue = ReturnType<typeof evaluateNumericAggregate> | FailureValue | {kind:'blank'};
type PivotLabel = string | CacheValue | undefined;
type RowNode = {rows: CacheRecord[];children: Map<number, RowNode>};
type ReportRow = {kind: string;repeat: number;path: number[];labels: PivotLabel[];data: AggregateValue[]};
type PivotSummary = 'none' | 'top' | 'bottom';
type PivotGroupToggle = {summary: PivotSummary} | {field: number;item: number;collapsed: boolean;summary?: never};
type PivotGroupEdit = {kind?: string;sheetId?: string;pivotId?: string;rowIndex?: number;collapsed?: boolean;summary?: string};

function required<T>(item:T|undefined) {
    if (item===undefined) throw new Error('This PivotTable layout cannot be safely updated.');
    return item;
}

function pivotData(ast: {workbook:{partPath:string;advancedData?:PivotCatalog};worksheets:SpreadsheetDataToolView['worksheets']}) {
    return {catalog:ast.workbook.advancedData,sheets:ast.worksheets};
}

const totals = new Map([['sum','SUM'],['average','AVERAGE'],['count','COUNTA'],['countNums','COUNT'],['max','MAX'],['min','MIN']]);
const inline = (text: PivotLabel): XlsxTypedCellContentEdit => ({kind:'inlineString',value:{kind:'plain',text:String(text ?? '(blank)')}});
const blank = {kind:'blank'} as const;
const attr = (name: string)=>ooxmlName('',name,'');
const ref = (row: number,column: number)=>formatXlsxCellReference({row,column});

export function pivotGroupCache(catalog: PivotCatalogView | undefined,table: PivotTable): PivotCache | undefined {
    return catalog?.pivotCacheDefinitions?.find((cache)=>cache.cacheId===table.cacheId
        && (!table.cachePartPath || cache.partPath===table.cachePartPath));
}

function valueSource(cache: PivotCache, measure: PivotDataField) {
    const field=cache.fields[measure.field];
    if (field?.databaseField && !field.formula) return (row: CacheRecord)=>row[measure.field];
    // A proportional charge can be evaluated per record without executing an arbitrary field formula.
    const product=/^=?\s*([^*]+?)\s*\*\s*(-?\d+(?:\.\d+)?)\s*$/u.exec(field?.formula ?? '');
    if (!product?.[1]) return;
    const name=product[1].replace(/^'|'$/gu,'');
    const base=cache.fields.find(item=>item.databaseField && item.name===name);
    if (!base || measure.subtotal!=='sum') return;
    return (row: CacheRecord)=>{const value=row[base.index];return typeof value==='number'?value*Number(product[2]):null;};
}

export function canRebuildPivotRows(table: PivotTable,cache: PivotCache | undefined) {
    if(unsupportedRefresh(table))return false;
    const axes=table.rowAxis?.fields;
    // A change in member count moves line ordinals. Do not guess a
    // correspondence for line records with unspecified axis or host.
    if(table.subtotalExtensions?.some((item)=>item.binding.startsWith('unresolved')))return false;
    if (!cache?.records?.rows?.length || !table.location || !axes?.length || axes.length>16
        || table.columnAxis?.fields.some((index)=>index!==-2) || !table.dataFields.length
        || !['compact','outline','tabular'].includes(table.layout?.mode)) return false;
    if (table.dataFields.some((measure)=>!['normal','percentOfTotal'].includes(measure.showDataAs)
        || (!totals.has(measure.subtotal)&&!(measure.aggregationType&&isPivotAggregation(measure.aggregationType))) || !valueSource(cache,measure))) return false;
    return axes.every((index)=>{
        if(index===undefined)return false;
        const field=cache.fields[index],group=field?.group;
        return table.fields[index]?.items.length && field && !field.formula && (group
            ? group.items?.length && (group.members?.length || group.range && ['months','quarters','years','range'].includes(group.range.kind))
            : field.sharedItems?.length);
    });
}

function isSubtotal(table: PivotTable,slot: number,kind: string) {
    return kind==='default'||table.subtotalExtensions?.some((item)=>item.binding==='field'&&
        item.field===table.rowAxis.fields[slot]&&item.subtotals.some((entry)=>entry.itemKind===kind));
}

// A group can have several adjacent subtotal rows before its first detail.
function groupCollapsed(table: PivotTable,index: number) {
    const items=table.rowAxis.items,row=required(items[index]);
    let next: typeof row | undefined;
    do {next=items[++index]} while(next&&next.repeat===row.repeat&&next.indexes[0]===row.indexes[0]&&
        isSubtotal(table,row.repeat,next.kind));
    return !next||next.kind==='grand'||next.repeat<=row.repeat;
}

export function canEditPivotGroup(table: PivotTable,cache: PivotCache | undefined,axis: string,slot: number,entryKind: string) {
    return axis==='row' && slot<table.rowAxis.fields.length-1 && canRebuildPivotRows(table,cache)
        && (entryKind==='data'||isSubtotal(table,slot,entryKind));
}

function cacheMember(cache: PivotCache,field: CacheField,record: CacheRecord) {
    if (!field.group) return field.sharedItems.findIndex((item)=>Object.is(item,record[field.index]));
    const {base,range,members,items}=field.group;
    if (base===undefined) return -1;
    const raw=record[base];
    if (members.length) return members[required(cache.fields[base]).sharedItems.findIndex((item)=>Object.is(item,raw))] ?? -1;
    if (range?.kind==='range') return typeof raw==='number' && range.start!==undefined ? Math.floor((raw-range.start)/range.interval) : -1;
    const date=new Date(String(raw)),first=new Date(range?.startDate ?? '');
    if (!range||!Number.isFinite(date.getTime())||!Number.isFinite(first.getTime())) return -1;
    if (range.kind==='years') return date.getUTCFullYear()-first.getUTCFullYear();
    const month=date.getUTCMonth(),start=first.getUTCMonth();
    if (range.kind==='months') return items.length===12 ? month : (month-start+12)%12;
    if (range.kind==='quarters') return items.length===4 ? Math.floor(month/3) : (Math.floor(month/3)-Math.floor(start/3)+4)%4;
    return -1;
}

function aggregate(measure: PivotDataField,values: (CacheValue | undefined)[],custom: string | undefined): AggregateValue {
    const type=custom??measure.subtotal;
    if(isPivotAggregation(type)&&type!=='median'){
        const keys=values.filter(value=>value!=null).map(value=>JSON.stringify(value));
        return {kind:'number',value:pivotDuplicateCount(type,keys)};
    }
    const operation=type==='median'?'MEDIAN':totals.get(type);
    if (operation==='COUNTA') return {kind:'number',value:values.filter(value=>value!=null).length};
    if (operation==='COUNT') return {kind:'number',value:values.filter(value=>typeof value==='number').length};
    const failure=values.find((value):value is FailureValue=>typeof value==='object'&&value!==null&&value.kind==='error');
    return failure ?? evaluateNumericAggregate(operation,values.filter(value=>typeof value==='number'));
}

// Rebuild a hierarchy from its cached members, applying page filters before subtotals.
function reportRows(table: PivotTable,cache: PivotCache,selected: Map<number, Set<number>> | undefined,toggle: PivotGroupToggle | undefined) {
    const axes=table.rowAxis.fields.map(index=>{
        const field=required(index);
        const definition=required(table.fields[field]);
        const members=new Map(definition.items.map((item,id)=>[item.cacheIndex,id]));
        return {field,definition,members,source:required(cache.fields[field])};
    });
    const tabular=table.layout.mode==='tabular';
    const items=table.rowAxis.items;
    const collapsed=new Map<string,boolean>();
    for (const [index,item] of items.entries()) {
        if (!isSubtotal(table,item.repeat,item.kind)||!axes[item.repeat]?.definition.subtotalTop) continue;
        const level=item.repeat;
        const key=required(axes[level]).field+':'+item.indexes[0];
        if (!collapsed.has(key)) collapsed.set(key,groupCollapsed(table,index));
    }
    const pages=table.pageFields.flatMap(page=>{
        if (page.selected===undefined) return [];
        const field=required(page.field);
        const member=table.fields[field]?.items[page.selected]?.cacheIndex ?? page.selected;
        return [{source:required(cache.fields[field]),member}];
    });
    const root: RowNode={rows:[],children:new Map<number, RowNode>()};
    for (const row of required(cache.records).rows) {
        if (pages.some(({source,member})=>cacheMember(cache,source,row)!==member)) continue;
        const members=axes.map(({source,members})=>{
            const id=cacheMember(cache,source,row);
            const item=members.get(id);
            if (id<0 || item===undefined) throw new Error('A cached record has no matching PivotTable member.');
            return item;
        });
        if (members.some((id,level)=>{
            const {field,definition}=required(axes[level]);
            const member=required(definition.items[id]);
            const visible=selected?.get(field);
            return visible ? member.cacheIndex===undefined || !visible.has(member.cacheIndex) : member.hidden;
        })) continue;
        let branch=root;
        branch.rows.push(row);
        for (const index of members) {
            let child=branch.children.get(index);
            if (!child) {
                child={rows:[],children:new Map<number, RowNode>()};
                branch.children.set(index,child);
            }
            branch=child;
            branch.rows.push(row);
        }
    }
    if (!root.rows.length) throw new Error('筛选组合没有匹配的透视表记录。');
    const measures=table.dataFields.map(measure=>({measure,read:required(valueSource(cache,measure))}));
    const overrides=new Map<number,readonly SubtotalEntry[]>();
    for (const item of table.subtotalExtensions??[]) {
        if (item.binding==='field'&&item.subtotals.length)
            overrides.set(required(item.field),[...item.subtotals].sort((a,b)=>required(a.itemLocation)-required(b.itemLocation)));
    }
    const totalsOf=(rows: CacheRecord[],custom?: string)=>measures.map(({measure,read})=>aggregate(measure,rows.map(read),custom));
    const grand=totalsOf(root.rows);
    const output: ReportRow[]=[];
    function emit(branch: RowNode,path: number[],kind: string,repeat: number,heading=false,custom?: string) {
        const entries=kind==='default'&&!custom&&overrides.get(required(axes[path.length-1]).field);
        if(entries){
            for(const entry of entries)emit(branch,path,required(entry.itemKind),repeat,false,entry.subtotalType);
            return;
        }
        if (output.length>=10000) throw new Error('The expanded pivot report is too large.');
        const data=totalsOf(branch.rows,custom).map((content,index: number): AggregateValue=>{
            if (table.dataFields[index]?.showDataAs!=='percentOfTotal') return content;
            const overall=grand[index];
            if (content.kind!=='number'||overall?.kind!=='number') return content;
            const total=overall.value;
            return total ? {kind:'number',value:content.value/total} : {kind:'error',code:'#DIV/0!'};
        });
        const labels=path.map((item,slot)=>{
            const {definition,source}=required(axes[slot]);
            const member=required(definition.items[item]);
            return member.caption ?? (member.cacheIndex===undefined?undefined:(source.group?.items ?? source.sharedItems)[member.cacheIndex]);
        });
        output.push({kind,repeat,path,labels,data:heading?data.map(()=>blank):data});
    }
    function walk(branch: RowNode,path: number[],repeat: number) {
        const level=path.length,{field,definition}=required(axes[level]);
        let first=true;
        for (const [id,child] of [...branch.children].sort(([a],[b])=>a-b)) {
            const next=[...path,id],key=field+':'+id;
            const folded=toggle&&!toggle.summary&&toggle.field===field&&toggle.item===id ? toggle.collapsed
                : required(definition.items[id]).detailsHidden ?? collapsed.get(key) ?? false;
            const shared=first ? repeat : level;
            if (level===axes.length-1) emit(child,next,'data',shared);
            else if(folded)emit(child,next,'default',shared);
            else {
                const mode=toggle?.summary??(!overrides.has(field)&&definition.defaultSubtotal===false?'none':definition.subtotalTop===false?'bottom':'top');
                const header=!tabular||mode==='top';
                if(header)emit(child,next,mode==='top'?'default':'data',shared,mode!=='top');
                walk(child,next,header?level+1:shared);
                if(mode==='bottom')emit(child,next,'default',shared);
            }
            first=false;
        }
    }
    walk(root,[],0);
    if (items.some((item)=>item.kind==='grand')) emit(root,[],'grand',0);
    return output;
}

const occupied=(content:CellContent|undefined)=>content!==undefined&&content.kind!=='blank';

function checkExtent(catalog: PivotCatalog,worksheet: ToolSheet,table: PivotTable,range: XlsxCellRangeReference,start: number,end: number) {
    const width=range.end.column-range.start.column+1;
    if (end>MAX_XLSX_ROW || (Math.max(end,range.end.row)-range.start.row+1)*width>100000)
        throw new Error('The expanded pivot report exceeds the available rows.');
    const overlaps=(other: XlsxCellRangeReference)=>other.start.row<=end && other.end.row>range.end.row
        && other.start.column<=range.end.column && other.end.column>=range.start.column;
    if (end>range.end.row && [...(worksheet.tables??[]).map((item)=>item.range),...worksheet.mergedRanges.map((merge)=>merge.reference),
        ...catalog.pivotTables.filter((other)=>other!==table&&other.sourcePart===table.sourcePart).map((other)=>other.location?.reference)]
        .some(reference=>reference && overlaps(parseXlsxCellRangeReference(reference)))) {
        throw new Error('A merged area or another table occupies the expanded pivot report.');
    }
    for (const cell of worksheet.cells) {
        if (cell.row<start || cell.row>Math.max(end,range.end.row)
            || cell.column<range.start.column || cell.column>range.end.column) continue;
        if (cell.formula||cell.metadata||cell.row>range.end.row && occupied(cell.content))
            throw new Error('An existing value or formula occupies the pivot output.');
    }
}

// A field that declares automatic subtotals also needs the corresponding
// terminal item. Keep the ordinals of all data members and page selections.
function completeSubtotalItems(table: PivotTable, fields: OoxmlXmlElement[], toggle: PivotGroupToggle | undefined, ns: string) {
    const parents = new Set(table.rowAxis.fields.slice(0, -1));
    for (const field of table.fields) {
        const { index, items, axis } = field;
        if (axis !== 'axisRow' && axis !== 'axisPage' && axis !== 'axisCol') continue;
        const automatic = toggle?.summary && parents.has(index) ? toggle.summary !== 'none' : field.defaultSubtotal;
        if (!automatic || field.subtotals.length || !items.length ||
            !items.every((item) => item.kind === 'data' && item.cacheIndex !== undefined)) continue;
        const list = required(firstOoxmlElement(required(fields[index]), ns, 'items'));
        const marker = ooxmlElement(ooxmlName(list.name.prefix, 'item', ns), [{ name: attr('t'), value: 'default' }]);
        list.children.push(marker);
        setOoxmlAttribute(list, attr('count'), String(items.length + 1));
    }
}

function writeHierarchy(entries: Map<string, Uint8Array>,table: PivotTable,range: XlsxCellRangeReference,end: number,rows: ReportRow[],selected: Map<number, Set<number>> | undefined,toggle: PivotGroupToggle | undefined) {
    const document=readXlsxPartTree(entries,table.partPath);
    const root=required(document.children.find(node=>node.kind==='element')),ns=root.name.namespaceUri;
    const fields=childOoxmlElements(required(firstOoxmlElement(root,ns,'pivotFields')),ns,'pivotField');
    const members=(index: number)=>childOoxmlElements(required(firstOoxmlElement(required(fields[index]),ns,'items')),ns,'item');
    if(toggle?.summary){
        for(const index of table.rowAxis.fields.slice(0,-1)){
            const field=required(fields[required(index)]);
            setOoxmlAttribute(field,attr('defaultSubtotal'),toggle.summary==='none'?'0':'1');
            setOoxmlAttribute(field,attr('subtotalTop'),toggle.summary==='top'?'1':'0');
        }
    }else if (toggle) setOoxmlAttribute(required(members(toggle.field)[toggle.item]),attr('sd'),toggle.collapsed?'1':'0');
    for (const [field,visible] of selected??[]) {
        const nodes=members(field);
        for (const [i,item] of required(table.fields[field]).items.entries()) {
            if (item.cacheIndex!==undefined && item.hidden===visible.has(item.cacheIndex))
                setOoxmlAttribute(required(nodes[i]),attr('h'),item.hidden?'0':'1');
        }
    }
    completeSubtotalItems(table, fields, toggle, ns);
    const rowItems=required(firstOoxmlElement(root,ns,'rowItems'));
    const name=(local: string)=>ooxmlName(root.name.prefix,local,ns);
    const generated=rows.map(({kind,path,repeat})=>{
        const attributes: OoxmlXmlAttribute[]=[];
        if (kind!=='data') attributes.push({name:attr('t'),value:kind});
        if (repeat) attributes.push({name:attr('r'),value:String(repeat)});
        const indexes=path.slice(repeat);
        if (kind!=='data') indexes.push(0);
        return ooxmlElement(name('i'),attributes,indexes.map((index: number)=>
            ooxmlElement(name('x'),index ? [{name:attr('v'),value:String(index)}] : [])));
    });
    const old=new Set(childOoxmlElements(rowItems,ns,'i'));
    rowItems.children=[...generated,...rowItems.children.filter(node=>node.kind!=='element'||!old.has(node))];
    setOoxmlAttribute(rowItems,attr('count'),String(rows.length));
    setOoxmlAttribute(required(firstOoxmlElement(root,ns,'location')),attr('ref'),ref(range.start.row,range.start.column)+':'+ref(end,range.end.column));
    writeXlsxPartTree(entries,table.partPath,document);
}

// Pivot charts in this layout plot the top-level totals, never the child rows or grand total.
function updateLinkedChart(entries: Map<string, Uint8Array>,chart: XlsxPivotChartLink,worksheet: { name: string },range: XlsxCellRangeReference,firstDataColumn: number,rows: ReportRow[],firstRow: number) {
    const document=readXlsxPartTree(entries,chart.chartPart);
    const root=required(document.children.find(node=>node.kind==='element'));
    const {namespaceUri:ns,prefix}=root.name;
    const series=findOoxmlElements(root,ns,'ser');
    const points=rows.flatMap((row,index)=>row.path.length===1 ? [{row:firstRow+index,label:row.labels[0],value:row.data[0]?.kind==='number'?row.data[0].value:undefined}] : []);
    if (series.length!==1 || !points.length || points.some(point=>typeof point.value!=='number'))
        throw new Error('This PivotChart does not have a single category and value series.');
    const data=new Map<string,(string|number|undefined)[]>();
    for (const [container,kind,key,offset] of [['cat','strRef','label',0],['val','numRef','value',firstDataColumn]] as const) {
        const parent=firstOoxmlElement(required(series[0]),ns,container);
        const reference=parent && firstOoxmlElement(parent,ns,kind);
        const formula=reference && firstOoxmlElement(reference,ns,'f');
        if (!formula) throw new Error('The PivotChart requires a native worksheet reference.');
        const quoted="'"+worksheet.name.replaceAll("'","''")+"'!";
        const addresses=points.map(point=>quoted+ref(point.row,range.start.column+offset).replace(/^([A-Z]+)([0-9]+)$/u,'$$$1$$$2'));
        const source=addresses.length===1 ? required(addresses[0]) : '('+addresses.join(',')+')';
        formula.children=[{kind:'text',value:source}];
        data.set(source,points.map(point=>{
            const value=point[key];
            return value===undefined||typeof value==='number'?value:String(value);
        }));
    }
    refreshChartCaches(entries,{part:chart.chartPart,document,root,ns,prefix},formula=>data.get(formula));
}

export function writePivotRows(entries: Map<string, Uint8Array>,ast: SpreadsheetSnapshot,table: PivotTable,selected: Map<number, Set<number>> | undefined,toggle?: PivotGroupToggle) {
    const {catalog,sheets}=pivotData(ast),cache=pivotGroupCache(catalog,table);
    const sheet=[...sheets.values()].find(sheet=>sheet.partPath===table.sourcePart);
    if (!catalog || !cache || !table.location || !sheet || pivotLocked(sheet.protection) || sheet.opaqueSource || !canRebuildPivotRows(table,cache))
        throw new Error('This PivotTable layout cannot be safely updated.');
    const rows=reportRows(table,cache,selected,toggle);
    const range=parseXlsxCellRangeReference(table.location.reference);
    const start=range.start.row+table.location.firstDataRow,end=start+rows.length-1;
    const values=table.location.firstDataColumn;
    if (range.end.column-range.start.column+1!==values+table.dataFields.length)
        throw new Error('Unexpected number of value columns in the saved PivotTable.');
    checkExtent(catalog,sheet,table,range,start,end);
    const source=new Map(sheet.cells.map(cell=>[cell.reference,cell]));
    const templates=new Map<string,number>();
    for (const [index,item] of table.rowAxis.items.entries()) {
        const key=item.kind+':'+item.repeat;
        if (!templates.has(key)) templates.set(key,start+index);
    }
    const writes:ReportCell[]=[];
    for (let row=start;row<=Math.max(end,range.end.row);row++) {
        const output=rows[row-start];
        const template=output && (templates.get(output.kind+':'+output.repeat) ?? start);
        for (let column=range.start.column;column<=range.end.column;column++) {
            const offset=column-range.start.column;
            let content: XlsxTypedCellContentEdit=blank;
            if (output) {
                const {kind,labels,data}=output;
                if (offset>=values) content=required(data[offset-values]);
                else if (kind==='grand') {
                    if (!offset) content=inline(table.grandTotalCaption ?? 'Grand Total');
                } else if (table.layout.mode==='compact') {
                    if (!offset) content=inline(labels.at(-1));
                } else if (table.layout.mode==='tabular' ? offset<labels.length : offset===labels.length-1) {
                    content=inline(labels[offset]);
                }
            }
            const styleIndex=template && source.get(ref(template,column))?.styleIndex;
            const cell=ref(row,column);
            // A translated subtotal must not leave its fill on a detail or an emptied row.
            const reset=source.get(cell)?.styleIndex!==undefined;
            writes.push({cell,content,...(styleIndex===undefined && !reset ? {} : {styleIndex:styleIndex??0})});
        }
    }
    assertPivotWrites(ast,sheet,writes);
    writeHierarchy(entries,table,range,end,rows,selected,toggle);
    applyXlsxNativeReportCellWrites(entries,{sheetId:sheet.id,writes});
    if (selected || table.fields.some((field)=>field.items.some((item)=>item.hidden))) for (const chart of catalog?.pivotLinks?.charts??[]) {
        if (chart.worksheetPivot && chart.name.toLowerCase()===table.name.toLowerCase() && chart.sheet===sheet.name)
            updateLinkedChart(entries,chart,sheet,range,values,rows,start);
    }
    invalidateXlsxCalculationChain(entries);
}

export function applyXlsxPivotGroup(entries: Map<string, Uint8Array>,ast: SpreadsheetSnapshot,edit: PivotGroupEdit) {
    const {catalog,sheets}=pivotData(ast);
    const worksheet=edit.sheetId===undefined?undefined:sheets.get(edit.sheetId);
    const table=catalog?.pivotTables.find((item)=>item.id===edit.pivotId && item.sourcePart===worksheet?.partPath);
    if(table&&table.rowAxis.fields.length>1&&(edit.summary==='none'||edit.summary==='top'||edit.summary==='bottom')){
        writePivotRows(entries,ast,table,undefined,{summary:edit.summary});return;
    }
    const row=edit.rowIndex===undefined?undefined:table?.rowAxis.items[edit.rowIndex];
    const cache=table && pivotGroupCache(catalog,table);
    if (!table || edit.rowIndex===undefined || !row || !table.showDrill || typeof edit.collapsed!=='boolean'
        || !canEditPivotGroup(table,cache,'row',row.repeat,row.kind)) {
        throw new Error('This PivotTable layout cannot change the selected group.');
    }
    const field=table.rowAxis.fields[row.repeat],item=row.indexes[0];
    const member=field===undefined || item===undefined?undefined:table.fields[field]?.items[item];
    if (field===undefined || item===undefined || !member || member.hidden || member.cacheIndex===undefined) throw new Error('The selected pivot group was not found.');
    const collapsed=member.detailsHidden ?? (isSubtotal(table,row.repeat,row.kind)&&groupCollapsed(table,edit.rowIndex));
    if (collapsed!==edit.collapsed) writePivotRows(entries,ast,table,undefined,{field,item,collapsed:edit.collapsed});
}
