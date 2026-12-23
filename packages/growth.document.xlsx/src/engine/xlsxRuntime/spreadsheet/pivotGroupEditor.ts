import type { SpreadsheetEdit, SpreadsheetSnapshot, XlsxWorksheetCellModel } from './spreadsheetTypes.js';
import type { OoxmlXmlElement, XlsxCellRangeReference } from '@mokrew/document/opc/ooxml/index';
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

const totals = new Map([['sum','SUM'],['average','AVERAGE'],['count','COUNTA'],['countNums','COUNT'],['max','MAX'],['min','MIN']]);
const inline = (text: string) => ({kind:'inlineString',value:{kind:'plain',text:String(text ?? '(blank)')}});
const blank = {kind:'blank'};
const attr = (name: string)=>ooxmlName('',name,'');
const ref = (row: number,column: number)=>formatXlsxCellReference({row,column});

export function pivotGroupCache(catalog: Record<string, any>,table: Record<string, any>) {
    return catalog?.pivotCacheDefinitions?.find((cache: Record<string, any>)=>cache.cacheId===table.cacheId
        && (!table.cachePartPath || cache.partPath===table.cachePartPath));
}

function valueSource(cache: Record<string, any>, measure: Record<string, any>) {
    const field=cache.fields[measure.field];
    if (field?.databaseField && !field.formula) return (row: any)=>row[measure.field];
    // A proportional charge can be evaluated per record without executing an arbitrary field formula.
    const product=/^=?\s*([^*]+?)\s*\*\s*(-?\d+(?:\.\d+)?)\s*$/u.exec(field?.formula ?? '');
    const base=product && cache.fields.find((item: Record<string, any>)=>item.databaseField && item.name===product[1]!.replace(/^'|'$/gu,''));
    if (!base || measure.subtotal!=='sum') return;
    return (row: any)=>typeof row[base.index]==='number' ? row[base.index]*Number(product[2]) : null;
}

export function canRebuildPivotRows(table: Record<string, any>,cache: Record<string, any>) {
    if(unsupportedRefresh(table))return false;
    const axes=table.rowAxis?.fields;
    // A change in member count moves line ordinals. Do not guess a
    // correspondence for line records with unspecified axis or host.
    if(table.subtotalExtensions?.some((item: Record<string, any>)=>item.binding.startsWith('unresolved')))return false;
    if (!cache?.records?.rows?.length || !table.location || !axes?.length || axes.length>16
        || table.columnAxis?.fields.some((index: number)=>index!==-2) || !table.dataFields.length
        || !['compact','outline','tabular'].includes(table.layout?.mode)) return false;
    if (table.dataFields.some((measure: Record<string, any>)=>!['normal','percentOfTotal'].includes(measure.showDataAs)
        || (!totals.has(measure.subtotal)&&!isPivotAggregation(measure.aggregationType)) || !valueSource(cache,measure))) return false;
    return axes.every((index: number)=>{
        const field=cache.fields[index],group=field?.group;
        return table.fields[index]?.items.length && field && !field.formula && (group
            ? group.items?.length && (group.members?.length || ['months','quarters','years','range'].includes(group.range?.kind))
            : field.sharedItems?.length);
    });
}

function isSubtotal(table: Record<string, any>,slot: unknown,kind: string) {
    return kind==='default'||table.subtotalExtensions?.some((item: Record<string, any>)=>item.binding==='field'&&
        item.field===table.rowAxis.fields[slot as string]&&item.subtotals.some((entry: Record<string, any>)=>entry.itemKind===kind));
}

// A group can have several adjacent subtotal rows before its first detail.
function groupCollapsed(table: Record<string, any>,index: number) {
    const items=table.rowAxis.items,row=items[index];
    let next;
    do {next=items[++index]} while(next&&next.repeat===row.repeat&&next.indexes[0]===row.indexes[0]&&
        isSubtotal(table,row.repeat,next.kind));
    return !next||next.kind==='grand'||next.repeat<=row.repeat;
}

export function canEditPivotGroup(table: Record<string, any>,cache: any,axis: string,slot: number,entryKind: string) {
    return axis==='row' && slot<table.rowAxis.fields.length-1 && canRebuildPivotRows(table,cache)
        && (entryKind==='data'||isSubtotal(table,slot,entryKind));
}

function cacheMember(cache: Record<string, any>,field: Record<string, any>,record: Record<string, any>) {
    if (!field.group) return field.sharedItems.findIndex((item: any)=>Object.is(item,record[field.index]));
    const {base,range,members,items}=field.group;
    const raw=record[base];
    if (members.length) return members[cache.fields[base].sharedItems.findIndex((item: any)=>Object.is(item,raw))] ?? -1;
    if (range?.kind==='range') return typeof raw==='number' ? Math.floor((raw-range.start)/range.interval) : -1;
    const date=new Date(String(raw)),first=new Date(range?.startDate);
    if (!Number.isFinite(date.getTime())||!Number.isFinite(first.getTime())) return -1;
    if (range.kind==='years') return date.getUTCFullYear()-first.getUTCFullYear();
    const month=date.getUTCMonth(),start=first.getUTCMonth();
    if (range.kind==='months') return items.length===12 ? month : (month-start+12)%12;
    if (range.kind==='quarters') return items.length===4 ? Math.floor(month/3) : (Math.floor(month/3)-Math.floor(start/3)+4)%4;
    return -1;
}

function aggregate(measure: Record<string, any>,values: any[],custom: any) {
    const type=custom??measure.subtotal;
    if(isPivotAggregation(type)&&type!=='median'){
        const keys=values.filter(value=>value!=null).map(value=>JSON.stringify(value));
        return {kind:'number',value:pivotDuplicateCount(type,keys)};
    }
    const operation=type==='median'?'MEDIAN':totals.get(type);
    if (operation==='COUNTA') return {kind:'number',value:values.filter(value=>value!=null).length};
    if (operation==='COUNT') return {kind:'number',value:values.filter(value=>typeof value==='number').length};
    return values.find(value=>value?.kind==='error') ?? evaluateNumericAggregate(operation,values.filter(value=>typeof value==='number'));
}

// Rebuild a hierarchy from its cached members, applying page filters before subtotals.
function reportRows(table: Record<string, any>,cache: Record<string, any>,selected: Map<number, any> | undefined,toggle: Record<string, any>) {
    const axes=table.rowAxis.fields;
    const tabular=table.layout.mode==='tabular';
    const items=table.rowAxis.items;
    const collapsed=new Map();
    for (const [index,item] of items.entries()) {
        if (!isSubtotal(table,item.repeat,item.kind)||!table.fields[axes[item.repeat]]?.subtotalTop) continue;
        const level=item.repeat;
        const key=axes[level]+':'+item.indexes[0];
        if (!collapsed.has(key)) collapsed.set(key,groupCollapsed(table,index));
    }
    const available=axes.map((index: number)=>new Map(table.fields[index].items.map((item: Record<string, any>,id: number)=>[item.cacheIndex,id])));
    const root={rows:[] as any[],children:new Map()};
    for (const row of cache.records.rows) {
        if (table.pageFields.some((page: Record<string, any>)=>{
            if (page.selected===undefined) return false;
            const member=table.fields[page.field]?.items[page.selected]?.cacheIndex ?? page.selected;
            return cacheMember(cache,cache.fields[page.field],row)!==member;
        })) continue;
        const members=axes.map((field: any,level: number)=>{
            const id=cacheMember(cache,cache.fields[field],row);
            const item=available[level].get(id);
            if (id<0 || item===undefined) throw new Error('A cached record has no matching PivotTable member.');
            return item;
        });
        if (members.some((id: string,level: number)=>{
            const field=axes[level],member=table.fields[field].items[id];
            return selected?.has(field) ? !selected.get(field).has(member.cacheIndex) : member.hidden;
        })) continue;
        let branch=root;
        branch.rows.push(row);
        for (const index of members) {
            if (!branch.children.has(index)) branch.children.set(index,{rows:[],children:new Map()});
            branch=branch.children.get(index);
            branch.rows.push(row);
        }
    }
    if (!root.rows.length) throw new Error('筛选组合没有匹配的透视表记录。');
    const values=table.dataFields.map((measure: any)=>valueSource(cache,measure));
    const overrides=new Map((table.subtotalExtensions??[]).filter((item: Record<string, any>)=>item.binding==='field'&&item.subtotals.length)
        .map((item: Record<string, any>)=>[item.field,[...item.subtotals].sort((a,b)=>a.itemLocation-b.itemLocation)]));
    const totalsOf=(rows: any[],custom?: any)=>table.dataFields.map((measure: any,i: number)=>aggregate(measure,rows.map(values[i]),custom));
    const grand=totalsOf(root.rows);
    const output: any[]=[];
    function emit(branch: Record<string, any>,path: any[],kind: string,repeat: number,heading=false,custom?: any) {
        const entries=kind==='default'&&!custom&&overrides.get(axes[path.length-1]);
        if(entries){
            for(const entry of entries as any[])emit(branch,path,entry.itemKind,repeat,false,entry.subtotalType);
            return;
        }
        if (output.length>=10000) throw new Error('The expanded pivot report is too large.');
        const data=totalsOf(branch.rows,custom).map((content: Record<string, any>,index: number)=>{
            if (table.dataFields[index].showDataAs!=='percentOfTotal') return content;
            if (content.kind!=='number'||grand[index].kind!=='number') return content;
            return grand[index].value ? {kind:'number',value:content.value/grand[index].value} : {kind:'error',code:'#DIV/0!'};
        });
        const labels=path.map((item,slot)=>{
            const field=axes[slot],member=table.fields[field].items[item],source=cache.fields[field];
            return member.caption ?? (source.group?.items ?? source.sharedItems)[member.cacheIndex];
        });
        output.push({kind,repeat,path,labels,data:heading?data.map(()=>blank):data});
    }
    function walk(branch: { children: Map<number, any>; rows: any[] },path: any[],repeat: number) {
        const level=path.length,field=axes[level];
        let first=true;
        for (const [id,child] of [...branch.children].sort(([a],[b])=>a-b)) {
            const next=[...path,id],key=field+':'+id;
            const folded=toggle?.field===field&&toggle.item===id ? toggle.collapsed
                : table.fields[field].items[id].detailsHidden ?? collapsed.get(key) ?? false;
            const shared=first ? repeat : level;
            if (level===axes.length-1) emit(child,next,'data',shared);
            else if(folded)emit(child,next,'default',shared);
            else {
                const mode=toggle?.summary??(!overrides.has(field)&&table.fields[field].defaultSubtotal===false?'none':table.fields[field].subtotalTop===false?'bottom':'top');
                const header=!tabular||mode==='top';
                if(header)emit(child,next,mode==='top'?'default':'data',shared,mode!=='top');
                walk(child,next,header?level+1:shared);
                if(mode==='bottom')emit(child,next,'default',shared);
            }
            first=false;
        }
    }
    walk(root,[],0);
    if (items.some((item: Record<string, unknown>)=>item.kind==='grand')) emit(root,[],'grand',0);
    return output;
}

function checkExtent(catalog: Record<string, any>,worksheet: Record<string, any>,table: Record<string, any>,range: XlsxCellRangeReference,end: number) {
    const width=range.end.column-range.start.column+1;
    if (end>MAX_XLSX_ROW || (Math.max(end,range.end.row)-range.start.row+1)*width>100000)
        throw new Error('The expanded pivot report exceeds the available rows.');
    const overlaps=(other: XlsxCellRangeReference)=>other.start.row<=end && other.end.row>range.end.row
        && other.start.column<=range.end.column && other.end.column>=range.start.column;
    if (end>range.end.row && [...(worksheet.tables??[]).map((item: Record<string, any>)=>item.range),...worksheet.mergedRanges.map((merge: Record<string, any>)=>merge.reference),
        ...catalog.pivotTables.filter((other: Record<string, any>)=>other!==table&&other.sourcePart===table.sourcePart).map((other: Record<string, any>)=>other.location?.reference)]
        .some(reference=>reference && overlaps(parseXlsxCellRangeReference(reference)))) {
        throw new Error('A merged area or another table occupies the expanded pivot report.');
    }
    for (const cell of worksheet.cells) {
        if (cell.row<range.start.row+table.location.firstDataRow || cell.row>Math.max(end,range.end.row)
            || cell.column<range.start.column || cell.column>range.end.column) continue;
        if (cell.formula||cell.metadata||cell.row>range.end.row && cell.content && cell.content.kind!=='blank')
            throw new Error('An existing value or formula occupies the pivot output.');
    }
}

// A field that declares automatic subtotals also needs the corresponding
// terminal item. Keep the ordinals of all data members and page selections.
function completeSubtotalItems(table: Record<string, any>, fields: OoxmlXmlElement[], toggle: Record<string, any>, ns: string) {
    const parents = new Set(table.rowAxis.fields.slice(0, -1));
    for (const field of table.fields) {
        const { index, items, axis } = field;
        if (axis !== 'axisRow' && axis !== 'axisPage' && axis !== 'axisCol') continue;
        const automatic = toggle?.summary && parents.has(index) ? toggle.summary !== 'none' : field.defaultSubtotal;
        if (!automatic || field.subtotals.length || !items.length ||
            !items.every((item: Record<string, unknown>) => item.kind === 'data' && item.cacheIndex !== undefined)) continue;
        const list = firstOoxmlElement(fields[index]!, ns, 'items')!;
        const marker = ooxmlElement(ooxmlName(list.name.prefix, 'item', ns), [{ name: attr('t'), value: 'default' }]);
        list.children.push(marker);
        setOoxmlAttribute(list, attr('count'), String(items.length + 1));
    }
}

function writeHierarchy(entries: Map<string, Uint8Array>,table: Record<string, any>,range: XlsxCellRangeReference,end: number,rows: any[],selected: Map<number, any>,toggle: Record<string, any>) {
    const document=readXlsxPartTree(entries,table.partPath);
    const root=document.children.find(node=>node.kind==='element')!,ns=root.name.namespaceUri;
    const fields=childOoxmlElements(firstOoxmlElement(root,ns,'pivotFields')!,ns,'pivotField');
    const members=(index: number)=>childOoxmlElements(firstOoxmlElement(fields[index]!,ns,'items')!,ns,'item');
    if(toggle?.summary){
        for(const index of table.rowAxis.fields.slice(0,-1)){
            setOoxmlAttribute(fields[index]!,attr('defaultSubtotal'),toggle.summary==='none'?'0':'1');
            setOoxmlAttribute(fields[index]!,attr('subtotalTop'),toggle.summary==='top'?'1':'0');
        }
    }else if (toggle) setOoxmlAttribute(members(toggle.field)[toggle.item]!,attr('sd'),toggle.collapsed?'1':'0');
    for (const [field,visible] of selected??[]) {
        const nodes=members(field);
        for (const [i,item] of table.fields[field].items.entries()) {
            if (item.cacheIndex!==undefined && item.hidden===visible.has(item.cacheIndex))
                setOoxmlAttribute(nodes[i]!,attr('h'),item.hidden?'0':'1');
        }
    }
    completeSubtotalItems(table, fields, toggle, ns);
    const rowItems=firstOoxmlElement(root,ns,'rowItems')!;
    const name=(local: string)=>ooxmlName(root.name.prefix,local,ns);
    const generated=rows.map(({kind,path,repeat})=>{
        const attributes=[];
        if (kind!=='data') attributes.push({name:attr('t'),value:kind});
        if (repeat) attributes.push({name:attr('r'),value:String(repeat)});
        const indexes=path.slice(repeat);
        if (kind!=='data') indexes.push(0);
        return ooxmlElement(name('i'),attributes,indexes.map((index: number)=>
            ooxmlElement(name('x'),index ? [{name:attr('v'),value:String(index)}] : [])));
    });
    const old=new Set(childOoxmlElements(rowItems,ns,'i'));
    rowItems.children=[...generated,...rowItems.children.filter(node=>!old.has(node as OoxmlXmlElement))];
    setOoxmlAttribute(rowItems,attr('count'),String(rows.length));
    setOoxmlAttribute(firstOoxmlElement(root,ns,'location')!,attr('ref'),ref(range.start.row,range.start.column)+':'+ref(end,range.end.column));
    writeXlsxPartTree(entries,table.partPath,document);
}

// Pivot charts in this layout plot the top-level totals, never the child rows or grand total.
function updateLinkedChart(entries: Map<string, Uint8Array>,chart: Record<string, any>,worksheet: { name: string },range: XlsxCellRangeReference,firstDataColumn: any,rows: any[],firstRow: any) {
    const document=readXlsxPartTree(entries,chart.chartPart);
    const root=document.children.find(node=>node.kind==='element')!;
    const {namespaceUri:ns,prefix}=root.name;
    const series=findOoxmlElements(root,ns,'ser');
    const points=rows.flatMap((row,index)=>row.path.length===1 ? [{row:firstRow+index,label:row.labels[0],value:row.data[0].value}] : []);
    if (series.length!==1 || !points.length || points.some(point=>typeof point.value!=='number'))
        throw new Error('This PivotChart does not have a single category and value series.');
    const data=new Map();
    for (const [container,kind,key,offset] of [['cat','strRef','label',0],['val','numRef','value',firstDataColumn]]) {
        const parent=firstOoxmlElement(series[0]!,ns,container);
        const reference=parent && firstOoxmlElement(parent,ns,kind);
        const formula=reference && firstOoxmlElement(reference,ns,'f');
        if (!formula) throw new Error('The PivotChart requires a native worksheet reference.');
        const quoted="'"+worksheet.name.replaceAll("'","''")+"'!";
        const addresses=points.map(point=>quoted+ref(point.row,range.start.column+offset).replace(/^([A-Z]+)([0-9]+)$/u,'$$$1$$$2'));
        const source=addresses.length===1 ? addresses[0] : '('+addresses.join(',')+')';
        formula.children=[{kind:'text',value:source!}];
        data.set(source,points.map(point=>point[key as keyof typeof point]));
    }
    refreshChartCaches(entries,{part:chart.chartPart,document,root,ns,prefix},(formula: unknown)=>data.get(formula));
}

export function writePivotRows(entries: Map<string, Uint8Array>,ast: SpreadsheetSnapshot,table: Record<string, any>,selected: Map<number, any> | undefined,toggle?: any) {
    const catalog=ast.workbook.advancedData,cache=pivotGroupCache(catalog,table);
    const sheet=[...ast.worksheets.values()].find(sheet=>sheet.partPath===table.sourcePart);
    if (!sheet || pivotLocked(sheet.protection) || sheet.opaqueSource || !canRebuildPivotRows(table,cache))
        throw new Error('This PivotTable layout cannot be safely updated.');
    const rows=reportRows(table,cache,selected,toggle);
    const range=parseXlsxCellRangeReference(table.location.reference);
    const start=range.start.row+table.location.firstDataRow,end=start+rows.length-1;
    const values=table.location.firstDataColumn;
    if (range.end.column-range.start.column+1!==values+table.dataFields.length)
        throw new Error('Unexpected number of value columns in the saved PivotTable.');
    checkExtent(catalog,sheet,table,range,end);
    const source=new Map(sheet.cells.map((cell: XlsxWorksheetCellModel)=>[cell.reference,cell]));
    const templates=new Map();
    for (const [index,item] of table.rowAxis.items.entries()) {
        const key=item.kind+':'+item.repeat;
        if (!templates.has(key)) templates.set(key,start+index);
    }
    const writes=[];
    for (let row=start;row<=Math.max(end,range.end.row);row++) {
        const output=rows[row-start];
        const template=output && (templates.get(output.kind+':'+output.repeat) ?? start);
        for (let column=range.start.column;column<=range.end.column;column++) {
            const offset=column-range.start.column;
            let content=blank;
            if (output) {
                const {kind,labels,data}=output;
                if (offset>=values) content=data[offset-values];
                else if (kind==='grand') {
                    if (!offset) content=inline(table.grandTotalCaption ?? 'Grand Total');
                } else if (table.layout.mode==='compact') {
                    if (!offset) content=inline(labels.at(-1));
                } else if (table.layout.mode==='tabular' ? offset<labels.length : offset===labels.length-1) {
                    content=inline(labels[offset]);
                }
            }
            const styleIndex=template && (source.get(ref(template,column)) as Record<string, any>)?.styleIndex;
            const cell=ref(row,column);
            // A translated subtotal must not leave its fill on a detail or an emptied row.
            const reset=(source.get(cell) as Record<string, any>)?.styleIndex!==undefined;
            writes.push({cell,content,...(styleIndex===undefined && !reset ? {} : {styleIndex:styleIndex??0})});
        }
    }
    assertPivotWrites(ast,sheet,writes);
    writeHierarchy(entries,table,range,end,rows,selected!,toggle);
    applyXlsxNativeReportCellWrites(entries,{sheetId:sheet.id,writes});
    if (selected || table.fields.some((field: Record<string, any>)=>field.items.some((item: Record<string, any>)=>item.hidden))) for (const chart of catalog.pivotLinks?.charts??[]) {
        if (chart.worksheetPivot && chart.name.toLowerCase()===table.name.toLowerCase() && chart.sheet===sheet.name)
            updateLinkedChart(entries,chart,sheet,range,values,rows,start);
    }
    invalidateXlsxCalculationChain(entries);
}

export function applyXlsxPivotGroup(entries: Map<string, Uint8Array>,ast: SpreadsheetSnapshot,edit: SpreadsheetEdit) {
    const worksheet=ast.worksheets.get(edit.sheetId);
    const catalog=ast.workbook.advancedData;
    const table=catalog?.pivotTables.find((item: Record<string, unknown>)=>item.id===edit.pivotId && item.sourcePart===worksheet?.partPath);
    const row=table?.rowAxis?.items[edit.rowIndex],cache=table && pivotGroupCache(catalog,table);
    if(table&&table.rowAxis.fields.length>1&&['none','top','bottom'].includes(edit.summary)){
        writePivotRows(entries,ast,table,undefined,{summary:edit.summary});return;
    }
    if (!row || !table.showDrill || typeof edit.collapsed!=='boolean'
        || !canEditPivotGroup(table,cache,'row',row.repeat,row.kind)) {
        throw new Error('This PivotTable layout cannot change the selected group.');
    }
    const field=table.rowAxis.fields[row.repeat],item=row.indexes[0];
    const member=table.fields[field].items[item];
    if (!member || member.hidden || member.cacheIndex===undefined) throw new Error('The selected pivot group was not found.');
    const collapsed=member.detailsHidden ?? (isSubtotal(table,row.repeat,row.kind)&&groupCollapsed(table,edit.rowIndex));
    if (collapsed!==edit.collapsed) writePivotRows(entries,ast,table,undefined,{field,item,collapsed:edit.collapsed});
}
