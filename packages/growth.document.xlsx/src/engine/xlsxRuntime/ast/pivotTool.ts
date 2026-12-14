// @ts-nocheck
import { dataToolContext } from './dataToolsView.js';
import { xlsxPivotPartPaths } from '../spreadsheet/pivotDefinitionEditor.js';
import { formatXlsxCellReference, MAX_XLSX_COLUMN, MAX_XLSX_ROW, parseXlsxCellRangeReference, parseXlsxCellReference } from '../spreadsheet/cellReference.js';
import { evaluateNumericAggregate } from '../spreadsheet/formulaCalculation.js';

const ref=(row,column)=>formatXlsxCellReference({row,column});
const overlap=(a,b)=>a.start.row<=b.end.row && b.start.row<=a.end.row && a.start.column<=b.end.column && b.start.column<=a.end.column;
const label=value=>({kind:'text',value});
const addressValue=value=>value.kind==='error' ? value.code : value.value ?? null;
const key=value=>JSON.stringify([value.kind,addressValue(value)]);
const caption=value=>value.kind==='blank' ? '(blank)' : addressValue(value);
const axisLabel=value=>value.kind==='blank'?label('(blank)'):value.kind==='date'?label(value.value):value;
const functions=new Map([['sum',['Sum','SUM']],['average',['Average','AVERAGE']],['count',['Count','COUNTA']],
  ['countNums',['Count Numbers','COUNT']],['max',['Max','MAX']],['min',['Min','MIN']]]);

function aggregate(values,operation) {
  if(operation==='COUNTA') return {kind:'number',value:values.filter(item=>item.kind!=='blank').length};
  if(operation!=='COUNT'){
    const error=values.find(item=>item.kind==='error');
    if(error) return error;
  }
  return evaluateNumericAggregate(operation,values.filter(item=>item.kind==='number').map(item=>item.value));
}

export function captureXlsxPivotSource(ast,command) {
  const input=dataToolContext(ast,{sheetId:command.sourceSheetId,range:command.range});
  const {sheet:source,range,width,height,value}=input;
  if(height<=1 || width<=1 || width*height>50_000) throw new Error('Choose a pivot source with unique header cells and at least one data row');
  const headers=Array.from({length:width},(_,column)=>{
    const cell=ref(range.start.row,range.start.column+column);
    const name=value(cell);
    if(name.kind!=='text' || !name.value.trim() || name.value.length>255) throw new Error('A pivot field needs a text label: '+cell);
    return name.value;
  });
  if(new Set(headers.map(item=>item.toLocaleLowerCase('und'))).size!==headers.length) throw new Error('Pivot fields must have distinct labels');
  const records=[];
  for(let row=range.start.row+1;row<=range.end.row;row+=1) {
    records.push(headers.map((_,offset)=>value(ref(row,range.start.column+offset))));
  }
  return {source,range,headers,records};
}

export function planNativeXlsxPivot(ast,command,editing) {
  const {source,range,headers,records}=editing?.data ?? captureXlsxPivotSource(ast,command);
  const width=headers.length;
  const {rowField=0,columnField=null,valueField=1,subtotal='sum'}=command;
  if(!functions.has(subtotal)) throw new Error('Unknown pivot value calculation');
  const indices=[rowField,valueField,...(columnField===null ? [] : [columnField])];
  if(new Set(indices).size!==indices.length || indices.some(index=>!Number.isInteger(index)||index<0||index>=width)) {
    throw new Error('Select different fields for pivot rows, columns, and values');
  }
  const sheet=ast.worksheets.get(command.sheetId);
  if(!sheet || sheet.opaqueSource || sheet.protection?.sheet) throw new Error('Pivot destination worksheet cannot be edited');
  const at=parseXlsxCellReference(command.destination);
  const grouping=editing?.grouping;
  const indexSets=headers.map((_,index)=>new Map(records.map(values=>[key(values[index]),values[index]])));
  const sortedValues=indices=>[...indices.values()].sort((a,b)=>String(caption(a)).localeCompare(String(caption(b)),'und',{numeric:true}));
  const axis=(index)=>{
    if(grouping?.field!==index) return sortedValues(indexSets[index]);
    const groupItems=new Map(records.map(row=>{
      const value=grouping.label(row[index]);
      return [key(value),value];
    }));
    return [...groupItems.values()].sort((first,second)=>grouping.position(first)-grouping.position(second));
  };
  // A report filter can remove all records for a member. Show the label only when
  // requested and never reintroduce members explicitly hidden by the row filter.
  if (editing?.presentation?.showAll && editing.scope && grouping?.field!==rowField) {
    const visible=editing.scope.axisSelections?.get(rowField);
    for (const record of editing.allRows??[]) {
      const value=record[rowField];
      if (!visible || visible.has(editing.scope.cacheIndex(rowField,value))) indexSets[rowField].set(key(value),value);
    }
  }
  const rowValues=axis(rowField);
  const colValues=columnField===null ? [] : axis(columnField);
  const [functionName,operation]=functions.get(subtotal);
  const fieldCaption=functionName+' of '+headers[valueField];
  const dataCaption=headers.includes('Values') ? 'Pivot values' : 'Values';
  const byRow=new Map(),byColumn=new Map(),byBoth=new Map();
  const add=(map,k,v)=>{ const bucket=map.get(k) ?? []; bucket.push(v); map.set(k,bucket); };
  for(const record of records) {
    const slot=index=>grouping?.field===index?grouping.label(record[index]):record[index];
    const r=key(slot(rowField)), c=columnField===null ? '' : key(slot(columnField)), value=record[valueField];
    add(byRow,r,value);add(byColumn,c,value);add(byBoth,r+' '+c,value);
  }
  // A leaf item has no child group to separate. Explicit per-item print breaks retain their spacer.
  const spacing=editing?.presentation?.insertBlankRow && (editing.table.rowAxis.fields.length>1||editing.presentation.insertPageBreak) ? Math.max(0,rowValues.length-1) : 0;
  const rowCount=rowValues.length+spacing+2+Number(columnField!==null);
  const columnCount=colValues.length+2;
  if(at.row+rowCount-1>MAX_XLSX_ROW || at.column+columnCount-1>MAX_XLSX_COLUMN || rowCount*columnCount>50_000) {
    throw new RangeError('The pivot output is too large for the destination');
  }
  const blank={kind:'blank'};
  const returned={
    name:editing?.table.name ?? nextPivotName(ast,command.name),cacheId:editing?.table.cacheId ?? nextCacheId(ast),sourceSheetId:source.id,sourceSheet:source.name,sourceRange:range.reference,
    headers,records,shared:indexSets.map((items,index)=>editing || index===rowField || index===columnField ? sortedValues(items) : []),
    rowField,columnField,valueField,subtotal,fieldCaption,dataCaption,sheetId:sheet.id,
    ...(grouping?{grouping,axisCacheIndexes:{
      ...(rowField===grouping.field?{[rowField]:rowValues.map(grouping.position)}:{}),
      ...(columnField===grouping.field?{[columnField]:colValues.map(grouping.position)}:{}),
    }}:{})
  };
  const filter=editing?.scope;
  if(filter) {
    returned.axisCacheIndexes={
      [rowField]:rowValues.map(value=>filter.cacheIndex(rowField,value)),
      ...(columnField===null?{}:{[columnField]:colValues.map(value=>filter.cacheIndex(columnField,value))}),
    };
    returned.hiddenAxisMembers={};
    returned.unusedAxisMembers={};
    const filteredFields=filter.axisSelections ?? new Map([[filter.field,new Set(returned.axisCacheIndexes[filter.field])]]);
    for(const [field,selected] of filteredFields) {
      if(!returned.axisCacheIndexes[field])continue;
      const drawn=new Set(returned.axisCacheIndexes[field]);
      returned.unusedAxisMembers[field]=[...selected].filter(index=>!drawn.has(index));
      returned.hiddenAxisMembers[field]=Array.from({length:filter.cacheSize(field)},(_,index)=>index)
        .filter(index=>!selected.has(index));
    }
  }
  const presentation=editing?.presentation;
  const axisHeading=presentation?.caption || headers[rowField];
  const report=columnField===null ? [[label(axisHeading),label(fieldCaption)]]
    : [[label(fieldCaption),label(headers[columnField]),...colValues.map(()=>blank)],
      [label(axisHeading),...colValues.map(axisLabel),label('Grand Total')]];
  for(const row of rowValues) {
    report.push([axisLabel(row),...colValues.map(column=>{
      const values=byBoth.get(key(row)+' '+key(column));
      return values ? aggregate(values,operation) : blank;
    }),byRow.has(key(row))?aggregate(byRow.get(key(row)),operation):blank]);
  }
  report.push([label('Grand Total'),...colValues.map(column=>aggregate(byColumn.get(key(column)),operation)),
    aggregate(records.map(record=>record[valueField]),operation)]);
  if (presentation && presentation.showDataAs!=='normal') {
    const first=columnField===null?1:2, last=report.length-1, end=columnCount-1;
    const raw=report.map(row=>row.map(v=>v.kind==='number'?v.value:undefined));
    const grand=raw[last][end];
    const {showDataAs:mode,baseField,baseItem}=presentation;
    const vertical=baseField===rowField;
    if (['difference','percent','percentDiff'].includes(mode)&&(!Number.isInteger(baseItem)||baseItem<0||
        baseItem>=(vertical?rowValues:colValues).length))throw new Error('请选择有效的透视基准项。');
    const running=new Map();
    for(let i=first;i<=last;i++)for(let j=1;j<=end;j++){
      const value=raw[i][j];
      if(value===undefined)continue;
      const base=vertical?raw[first+baseItem]?.[j]:raw[i][1+baseItem];
      const label=vertical?j:i;
      running.set(label,(running.get(label)??0)+value);
      if (['difference','percent','percentDiff','runTotal'].includes(mode)&&(vertical?i===last:j===end)){
        report[i][j]=blank; continue;
      }
      const result=mode==='percentOfTotal'?value/grand:mode==='percentOfRow'?value/raw[i][end]:
        mode==='percentOfCol'?value/raw[last][j]:mode==='index'?value*grand/(raw[i][end]*raw[last][j]):
        mode==='difference'?value-base:mode==='percent'?value/base:mode==='percentDiff'?(value-base)/base:running.get(label);
      report[i][j]=Number.isFinite(result)?{kind:'number',value:result}:{kind:'error',code:'#DIV/0!'};
    }
  }
  if (spacing) {
    const first=columnField===null?1:2;
    const data=report.splice(first,rowValues.length);
    const total=report.pop();
    for (const [index,row] of data.entries()) {
      if (index) report.push(Array(columnCount).fill(blank));
      report.push(row);
    }
    report.push(total);
  }
  if(presentation?.columnGrandTotals===false)report.pop();
  if(columnField!==null && presentation?.rowGrandTotals===false)for(const row of report)row.pop();
  const location=ref(at.row,at.column)+':'+ref(at.row+report.length-1,at.column+report[0].length-1);
  const target=parseXlsxCellRangeReference(location);
  const blockers=[];
  if(source.id===sheet.id && overlap(range,target)) blockers.push('Pivot destination overlaps its source range');
  for(const list of [sheet.mergedRanges,sheet.tables,(ast.workbook.advancedData?.pivotTables ?? []).filter(item=>item.sourcePart===sheet.partPath&&item.id!==editing?.table.id)]) {
    if(list?.some(item=>{
      const reference=item.reference ?? item.range ?? item.location?.reference;
      return reference && overlap(parseXlsxCellRangeReference(reference),target);
    })) blockers.push('Pivot destination overlaps a worksheet structure');
  }
  const prior=editing?.table.location && parseXlsxCellRangeReference(editing.table.location.reference);
  const insideOwnReport=cell=>prior && cell.row>=prior.start.row && cell.row<=prior.end.row
    && cell.column>=prior.start.column && cell.column<=prior.end.column;
  const occupied=new Set(sheet.cells.filter(cell=>(cell.content || cell.formula || cell.formulaMembership || cell.metadata)
    && !insideOwnReport(cell)).map(item=>item.reference));
  const rows=report.map((cells,i)=>({fields:cells.map((value,j)=>({
    cell:ref(at.row+i,at.column+j),value:addressValue(value),
    content:value.kind==='text' ? {kind:'inlineString',value:{kind:'plain',text:value.value}} : value,
  }))}));
  const collisions=rows.flatMap(row=>row.fields.map(field=>field.cell).filter(cell=>occupied.has(cell)));
  return {sheet,rows,collisions,blockers,definition:{...returned,location},destination:location};
}

function nextPivotName(ast,requested) {
  const existing=new Set((ast.workbook.advancedData?.pivotTables ?? []).map(item=>item.name.toLocaleLowerCase('und')));
  if(requested!==undefined && requested!=='') {
    if(typeof requested!=='string' || !/^[\p{L}_][\p{L}\p{N}_.]{0,127}$/u.test(requested)
      || existing.has(requested.toLocaleLowerCase('und'))) throw new Error('Use an available pivot table name');
    return requested;
  }
  let part=1;
  while(existing.has('pivottable'+part)) part+=1;
  return 'PivotTable'+part;
}

function nextCacheId(ast) {
  return Math.max(0,...(ast.workbook.pivotCaches ?? []).map(item=>item.cacheId),...(ast.workbook.advancedData?.pivotCacheDefinitions ?? []).map(item=>item.cacheId ?? 0))+1;
}

export function readXlsxPivotTool(ast,request) {
  if(request.view==='pivotSource') {
    const input=dataToolContext(ast,{sheetId:request.sourceSheetId,range:request.range});
    const {range,value,width,height}=input;
    if(width*height>50_000 || width<2 || height<2) throw new Error('Choose a pivot source with a header row and detail rows');
    return {fields:Array.from({length:width},(_,index)=>{
      const cell=ref(range.start.row,range.start.column+index);
      const header=value(cell);
      const numeric=Array.from({length:height-1},(_,offset)=>ref(range.start.row+offset+1,range.start.column+index))
        .some(cell=>value(cell).kind==='number');
      return {label:header.value ?? cell,index,numeric};
    })};
  }
  const plan=planNativeXlsxPivot(ast,request);
  return {name:plan.definition.name,destination:plan.destination,blockers:plan.blockers,collisions:plan.collisions.slice(0,30),
    collisionCount:plan.collisions.length,rows:plan.rows.slice(0,100).map(row=>row.fields.map(({cell,value})=>({cell,value})))};
}

export function stageXlsxPivotDefinition(ast,plan) {
  const edit=Object.freeze({...plan.definition,destinationPart:plan.sheet.partPath});
  const {recordsPart,cachePart,tablePart}=xlsxPivotPartPaths(ast.workbook.partPath,edit.cacheId);
  const primitive=value=>value.kind==='error' ? value : addressValue(value);
  const definition=Object.freeze({
    id:'workbook:pivot-cache-definition:'+edit.cacheId,cacheId:edit.cacheId,partPath:cachePart,
    source:Object.freeze({kind:'worksheet',sheetName:edit.sourceSheet,reference:edit.sourceRange}),
    recordCount:edit.records.length,saveData:true,refreshOnLoad:false,calculatedItems:Object.freeze([]),
    fields:Object.freeze(edit.headers.map((name,index)=>Object.freeze({index,name,databaseField:true,
      sharedItems:Object.freeze(edit.shared[index].map(primitive))}))),
    records:Object.freeze({partPath:recordsPart,count:edit.records.length,rows:Object.freeze(edit.records.map(row=>Object.freeze(row.map(primitive))))}),
  });
  const axes = index => {
    const item = (kind, indexes) => Object.freeze({ kind, indexes: Object.freeze(indexes), dataField: 0, repeat: 0 });
    return Object.freeze({
      fields: Object.freeze(index === null ? [] : [index]),
      items: Object.freeze(index === null ? [item('data', [0])]
        : [...edit.shared[index].map((_, at) => item('data', [at])), item('grand', [0])]),
    });
  };
  const table=Object.freeze({
    id:'worksheet:pivot-table:'+encodeURIComponent(tablePart),sourcePart:edit.destinationPart,partPath:tablePart,name:edit.name,
    cacheId:edit.cacheId,cachePartPath:cachePart,dataCaption:edit.dataCaption,refreshDataOnOpen:false,
    layout:Object.freeze({mode:'tabular',compact:false,outline:false,compactData:false,outlineData:false,indent:1}),
    location:Object.freeze({reference:edit.location,firstHeaderRow:Number(edit.columnField!==null),firstDataRow:edit.columnField===null?1:2,firstDataColumn:1}),
    fields:Object.freeze(edit.headers.map((_,index)=>Object.freeze({index,axis:index===edit.rowField?'axisRow':index===edit.columnField?'axisCol':undefined,
      dataField:index===edit.valueField,showAll:false, compact:false, outline:true, defaultSubtotal:false, subtotals:Object.freeze([]),
      items:Object.freeze(edit.shared[index].map((_,at)=>Object.freeze({cacheIndex:at,kind:'data',hidden:false})))}))),
    dataFields:Object.freeze([Object.freeze({name:edit.fieldCaption,field:edit.valueField,subtotal:edit.subtotal,
      showDataAs:'normal',baseField:-1,baseItem:1048832,numberFormatId:0})]),
    dataOnRows:false, rowAxis:axes(edit.rowField), columnAxis:axes(edit.columnField), pageFields:Object.freeze([]),
  });
  const advancedData=Object.freeze({...ast.workbook.advancedData,
    pivotCacheDefinitions:Object.freeze([...(ast.workbook.advancedData?.pivotCacheDefinitions ?? []),definition]),
    pivotTables:Object.freeze([...(ast.workbook.advancedData?.pivotTables ?? []),table]),cachedValuesMayBeStale:true,
  });
  const sheets=ast.preview.workbook.sheets.map(sheet=>sheet.id===edit.sheetId ? Object.freeze({
    ...sheet,pivotTables:Object.freeze([...(sheet.pivotTables ?? []),table]),
  }) : sheet);
  return {table,ast:Object.freeze({...ast,workbook:Object.freeze({...ast.workbook,advancedData}),
    preview:Object.freeze({...ast.preview,workbook:Object.freeze({...ast.preview.workbook,advancedData,sheets:Object.freeze(sheets)})}),
    gridEdits:Object.freeze([...ast.gridEdits,Object.freeze({kind:'sheet.addPivotDefinition',...edit})]),
    dirtyNodeIds:Object.freeze([...new Set([...ast.dirtyNodeIds,table.id,definition.id])]),
  })};
}
