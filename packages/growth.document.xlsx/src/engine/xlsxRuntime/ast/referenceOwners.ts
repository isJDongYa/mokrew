import { chartSheetOwners } from './chartSources.js';
import { cellAt } from './gridIndex.js';
import { sheetRange } from '@mokrew/document/sheet-layout';
import { tokenizeXlsxFormula } from '../spreadsheet/formulaLanguage.js';
import { isDeepStrictEqual } from 'node:util';

// The worksheet models for optional OOXML parts have different schemas. Only
// expose their address fields here, never user data, buffers or XML subtrees.
type Node = Record<string,any>;
type Owner = {kind:string;sheetId?:string;partPath:string;slot:string;id?:string;address:Node};
const fields = (node:Node,names:string[])=>Object.fromEntries(names.filter(k=>node[k]!==undefined).map(k=>[k,node[k]]));
const cacheStates = new WeakMap<object,Map<number,string>>();
function pivotStatus(ast:Node,cache:Node) {
  if(cache.invalid)return 'stale';
  const source=cache.source;
  const sheet=Array.from<Node>(ast.worksheets.values()).find(s=>s.name===source?.sheetName);
  const range=source?.reference && sheetRange(source.reference);
  const records=cache.records?.rows;
  if (!sheet || !range || !records || sheet.opaqueSource) return 'unavailable';
  if (range.end.row-range.start.row!==records.length) return 'stale';
  const width=range.end.column-range.start.column+1;
  if (width>cache.fields.length) return 'stale';
  for(let i=0;i<=records.length;i++){
    for(let col=0;col<width;col++){
      const v=cellAt<any>(sheet.cells,{row:range.start.row+i,column:range.start.column+col})?.content;
      const expected=i ? records[i-1]?.[col] : cache.fields[col]?.name;
      const actual=v?.kind==='inlineString'?v.value.text:v?.kind==='sharedString'?ast.sharedStrings[v.index]?.text:
        v?.kind==='date'?v.iso:v?.kind==='error'?v.code:v?.value??null;
      if (v?.kind==='date' && typeof expected==='string' && Date.parse(expected)===Date.parse(actual)) continue;
      if (expected!==actual) return 'stale';
    }
  }
  return 'current';
}

export function* referenceOwners(ast:Node, formulasOnly=false): Generator<Owner> {
  const workbook=ast.workbook;
  let states=cacheStates.get(ast);
  if (!states && !formulasOnly) {
    states=new Map();
    for (const cache of workbook.advancedData?.pivotCacheDefinitions??[]) states.set(cache.cacheId,pivotStatus(ast,cache));
    cacheStates.set(ast,states);
  }
  for (const [i,name] of (workbook.definedNames??[]).entries()) {
    const kind=/_xlnm\.print_titles/iu.test(name.name)?'print-titles':/_xlnm\.print_area/iu.test(name.name)?'print-area':'name';
    yield {kind,partPath:workbook.partPath,slot:String(i),id:name.id,...(name.scope?.sheetId && {sheetId:name.scope.sheetId}),address:fields(name,['name','localSheetId','formula'])};
  }
  if (!formulasOnly) for (const cache of workbook.advancedData?.pivotCacheDefinitions ?? [])
    yield {kind:'pivot-source',partPath:cache.partPath,slot:String(cache.cacheId),id:cache.id,
      address:{...fields(cache.source??{},['sheetName','reference','definedName']),cache:states?.get(cache.cacheId)}};
  if (!formulasOnly) for (const table of workbook.advancedData?.pivotTables ?? [])
    yield {kind:'pivot-output',partPath:table.partPath,slot:String(table.cacheId),id:table.id,
      address:{sheet:table.sourcePart,reference:table.location?.reference,cache:states?.get(table.cacheId)??'unavailable'}};
  for (const [sheetId,sheet] of [...ast.worksheets,...chartSheetOwners(workbook.sheets)]) {
    const owner = (kind:string,slot:string,node:Node,address:Node,partPath=sheet.partPath):Owner=>
      ({kind,sheetId,partPath,slot,...(node.id && {id:node.id}),address});
    for (const [kind,key,keys] of [
      ['merge','mergedRanges',['reference']],['validation','dataValidations',['ranges','formula1','formula2']],
      ['format','conditionalFormattingRules',['ranges','formulas']],['hyperlink','hyperlinks',['reference','location']],
      ['note','comments',['reference']],['thread','threadedComments',['reference']],['watch','cellWatches',['reference']],
      ['protected','protectedRanges',['ranges']],['sparkline','sparklines',['targetCell','dataFormula']],
      ['ignored-errors','ignoredErrors',['ranges']],['row-break','rowBreaks',['position','min','max']],
      ['column-break','columnBreaks',['position','min','max']],
    ] as const) {
      if(formulasOnly && !['validation','format','hyperlink','sparkline'].includes(kind))continue;
      const list=sheet[key]?.breaks ?? sheet[key];
      if (!Array.isArray(list)) continue;
      for (const [i,node] of list.entries()) yield owner(kind,String(i),node,fields(node,[...keys]),node.partPath);
    }
    for (const [i,group] of (sheet.sparklineGroups??[]).entries()) {
      if (group.dateAxisFormula) yield owner('sparkline-axis',String(i),group,fields(group,['dateAxisFormula']));
    }
    if (sheet.autoFilter) yield owner('filter','0',sheet.autoFilter,fields(sheet.autoFilter,['reference','range']));
    for (const [i,table] of (sheet.tables??[]).entries()) {
      yield owner('table',String(i),table,{reference:table.range?.reference ?? table.range ?? table.reference,
        filter:table.autoFilter?.reference ?? table.filter?.reference},table.partPath);
      for (const [j,column] of (table.columns??[]).entries()) {
        const formulas=fields(column,['calculatedColumnFormula','totalsRowFormula']);
        if (Object.keys(formulas).length) yield owner('table-formula',i+'.'+j,column,formulas,table.partPath);
      }
    }
    if (!sheet.pages && !formulasOnly) {
      for (const row of sheet.rows??[]) if (row.outlineLevel)
        yield owner('outline-row',String(row.index),row,fields(row,['index','outlineLevel','collapsed']));
    }
    for (const span of sheet.columnRanges??[]) if (span.outlineLevel)
      yield owner('outline-column',String(span.min),span,fields(span,['min','max','outlineLevel','collapsed']));
    for (const node of sheet.standaloneControls??[])
      yield owner('control',node.control.id,node,fields(node.control,['linkedCell','inputRange','textSource','groupLink']),node.control.propertyPartPath);
    for (const [index,drawing] of (sheet.drawings??[]).entries()) {
      const slot=String(drawing.numericId ?? index);
      yield owner('anchor',slot,drawing,{kind:drawing.kind,anchor:drawing.anchor,policy:drawing.anchorSource?.editAs},drawing.drawingPartPath);
      if (drawing.control) yield owner('control',slot,drawing,fields(drawing.control,['linkedCell','inputRange','textSource','groupLink']),drawing.control.propertyPartPath??drawing.drawingPartPath);
      if (drawing.chart?.titleSource?.formula) yield owner('chart-title',slot,drawing,{titleFormula:drawing.chart.titleSource.formula},drawing.chartPartPath);
      for (const [i,plot] of (drawing.chart?.plots??[]).entries()) {
        for (const [j,series] of (plot.series??[]).entries()) {
          const address=Object.fromEntries(Object.entries(series).filter(([key,v])=>/Formula$/u.test(key) && typeof v==='string'));
          yield owner('chart-series',slot+'.'+i+'.'+j,drawing,address,drawing.chartPartPath);
        }
      }
    }
  }
}

// These are lexical findings on the current AST, independent of the last
// calculation and of cached values in chart parts. Do not expose path names,
// formulas, validation messages or any other workbook text in the report.
export function* formulaReferenceFindings(ast:Node,selected?:string) {
  const sheets=new Set<string>(ast.workbook.sheets.map((s:Node)=>s.name.toLocaleLowerCase('und')));
  function* inspect(host:Owner,field:string,text:string,component?:number) {
    if (!text.includes('!') && !text.includes('[')) return;
    let tokens:readonly Node[];
    try {tokens=tokenizeXlsxFormula(text)}
    catch { return } // An unsupported syntax is not proof of a broken link.
    for (const token of tokens) {
      const scope=token.type==='sheet'?token.scope:undefined;
      const external=scope?.workbook!==undefined;
      const broken=token.type==='error'&&token.value==='#REF!';
      const missing=scope&&!external&&[scope.sheet,scope.sheetEnd].some(name=>name&&!sheets.has(name.toLocaleLowerCase('und')));
      if(!broken&&!external&&!missing)continue;
      yield {kind:'formula-reference', ownerKind:host.kind, partPath:host.partPath, slot:host.slot,
        ...(host.id!==undefined&&{sourceNodeId:host.id}), ...(host.sheetId&&{sheetId:host.sheetId}),
        ...(host.kind==='cell'&&{cell:host.slot}),field,...(component!==undefined&&{component}),
        offset:token.start, end:token.end,
        ...(external?{code:'XLSX_EXTERNAL_FORMULA_REFERENCE',severity:'info',message:'外部工作簿引用，不随本簿行列变化改写。'}:
          {code:'XLSX_BROKEN_FORMULA_REFERENCE',severity:'error',message:broken?'公式包含失效的 #REF! 引用。':'公式引用的工作表不存在。'})};
    }
  }
  for (const host of referenceOwners(ast,true)) {
    if(selected&&host.sheetId!==selected)continue;
    for(const [field,value] of Object.entries(host.address)) {
      if(field==='formulas'&&Array.isArray(value)){
        for (const [i,text] of value.entries()) if(typeof text==='string')yield* inspect(host,field,text,i);
      } else if (/formula[12]?$|^(?:location|inputRange|linkedCell|groupLink|textSource)$/iu.test(field)) {
        const text=typeof value==='string'?value:value?.text;
        if(typeof text==='string')yield* inspect(host,field,text);
      }
    }
  }
  for (const [sheetId,sheet] of ast.worksheets) {
    if ((selected && selected!==sheetId) || sheet.pages || sheet.opaqueSource) continue;
    for (const cell of sheet.cells??[]) {
      if(!cell.formula?.text || sheet.protection?.sheet &&
          sheet.cellPresentations?.get(cell.reference)?.resolvedStyle?.protection?.hidden) continue;
      yield* inspect({kind:'cell',id:cell.id,sheetId,partPath:sheet.partPath,slot:cell.reference,address:{}},'formula',cell.formula.text);
    }
  }
}

export function referenceChanges(before:Node,after:Node) {
  const key=(item:Owner)=>JSON.stringify([item.sheetId,item.partPath,item.kind,item.slot]);
  const original=new Map(Array.from(referenceOwners(before),r=>[key(r),r]));
  const changes=[];
  for (const item of referenceOwners(after)) {
    const id=key(item), old=original.get(id);
    original.delete(id);
    if (isDeepStrictEqual(old?.address,item.address)) continue;
    const {address,...owner}=item;
    changes.push({...owner,before:old?.address,after:address,
      ...(item.kind==='chart-series' && {cache:'refresh-required'})});
  }
  for (const {address,...owner} of original.values()) changes.push({...owner,before:address});
  return Object.freeze(changes.map(change=>Object.freeze(change)));
}
