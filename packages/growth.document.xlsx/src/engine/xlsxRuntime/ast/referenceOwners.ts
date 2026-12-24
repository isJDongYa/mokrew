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
import { optionalField } from '@mokrew/contracts/field-values';
import type {XlsxReadAst} from './agentView.js';
import type {XlsxPivotMetadata} from './pivotMetadataView.js';
import type {XlsxWorksheetDrawing} from '../spreadsheet/spreadsheetTypes.js';
import type {WorksheetTable} from '../spreadsheet/table.js';
import {isList} from '../spreadsheet/array.js';
import { chartSheetOwners } from './chartSources.js';
import { cellAt } from './gridIndex.js';
import { sheetRange } from '@mokrew/document/sheet-layout';
import { tokenizeXlsxFormula } from '../spreadsheet/formulaLanguage.js';
import { isDeepStrictEqual } from 'node:util';

// The worksheet models for optional OOXML parts have different schemas. Only
// expose their address fields here, never user data, buffers or XML subtrees.
type ReferenceAst = Pick<XlsxReadAst,'workbook'|'worksheets'|'sharedStrings'>;
type AddressValue = string|number|boolean|readonly string[]|XlsxWorksheetDrawing['anchor']
  |WorksheetTable['columns'][number]['calculatedColumnFormula']|undefined;
type Address = Readonly<Record<string,AddressValue>>;
type Owner = {kind:string;sheetId?:string;partPath:string;slot:string;id?:string|number;address:Address};
type Cache = NonNullable<XlsxPivotMetadata['pivotCacheDefinitions']>[number];

function fields<T extends object,const K extends readonly (keyof T)[]>(node:T,names:K) {
  const selected:Partial<Pick<T,K[number]>>={};
  for(const key of names) if(node[key]!==undefined) selected[key]=node[key];
  return selected;
}
const cacheStates = new WeakMap<object,Map<number|undefined,string>>();
function pivotStatus(ast:ReferenceAst,cache:Cache) {
  if(cache.invalid)return 'stale';
  const source=cache.source;
  const sheet=Array.from(ast.worksheets.values()).find(s=>s.name===source?.sheetName);
  const range=source?.reference && sheetRange(source.reference);
  const records=cache.records?.rows;
  if (!sheet || !range || !records || sheet.opaqueSource) return 'unavailable';
  if (range.end.row-range.start.row!==records.length) return 'stale';
  const width=range.end.column-range.start.column+1;
  if (width>cache.fields.length) return 'stale';
  for(let i=0;i<=records.length;i++){
    for(let col=0;col<width;col++){
      const v=cellAt(sheet.cells,{row:range.start.row+i,column:range.start.column+col})?.content;
      const expected=i ? records[i-1]?.[col] : cache.fields[col]?.name;
      const actual=v?.kind==='inlineString'?v.value?.text:v?.kind==='sharedString'?ast.sharedStrings[v.index]?.text:
        v?.kind==='date'?v.iso:v?.kind==='error'?v.code:v&&'value' in v?v.value??null:null;
      if (v?.kind==='date' && typeof expected==='string' && Date.parse(expected)===Date.parse(v.iso)) continue;
      if (expected!==actual) return 'stale';
    }
  }
  return 'current';
}

export function* referenceOwners(ast:ReferenceAst, formulasOnly=false): Generator<Owner, void, void> {
  const workbook=ast.workbook;
  let states=cacheStates.get(ast);
  if (!states && !formulasOnly) {
    states=new Map<number | undefined, string>();
    for (const cache of workbook.advancedData?.pivotCacheDefinitions??[]) states.set(cache.cacheId,pivotStatus(ast,cache));
    cacheStates.set(ast,states);
  }
  for (const [i,name] of (workbook.definedNames??[]).entries()) {
    const kind=/_xlnm\.print_titles/iu.test(name.name)?'print-titles':/_xlnm\.print_area/iu.test(name.name)?'print-area':'name';
    yield {kind,partPath:workbook.partPath,slot:String(i),id:name.id,...(name.scope?.sheetId && {sheetId:name.scope.sheetId}),address:fields(name,['name','localSheetId','formula'])};
  }
  if (!formulasOnly) for (const cache of workbook.advancedData?.pivotCacheDefinitions ?? [])
    yield {kind:'pivot-source',partPath:cache.partPath,slot:String(cache.cacheId),id:cache.id,
      address:{...(cache.source?fields(cache.source,['sheetName','reference','definedName']):{}),cache:states?.get(cache.cacheId)}};
  if (!formulasOnly) for (const table of workbook.advancedData?.pivotTables ?? [])
    yield {kind:'pivot-output',partPath:table.partPath,slot:String(table.cacheId),id:table.id,
      address:{sheet:table.sourcePart,reference:table.location?.reference,cache:states?.get(table.cacheId)??'unavailable'}};
  for (const [sheetId,sheet] of [...ast.worksheets,...chartSheetOwners(workbook.sheets)]) {
    const owner = (kind:string,slot:string,node:object,address:Address,partPath=sheet.partPath):Owner=>{
      const id='id' in node && (typeof node.id==='string'||typeof node.id==='number')?node.id:undefined;
      return {kind,sheetId,partPath,slot,...(id && {id}),address};
    };
    if ('cells' in sheet) {
      function* collect<T extends object>(kind:string,nodes:readonly T[]|undefined,address:(node:T)=>Address) {
        for(const [i,node] of (nodes??[]).entries()){
          const path='partPath' in node && typeof node.partPath==='string'?node.partPath:undefined;
          yield owner(kind,String(i),node,address(node),path);
        }
      }
      if(!formulasOnly) yield* collect('merge',sheet.mergedRanges,node=>fields(node,['reference']));
      yield* collect('validation',sheet.dataValidations,node=>fields(node,['ranges','formula1','formula2']));
      yield* collect('format',sheet.conditionalFormattingRules,node=>fields(node,['ranges','formulas']));
      yield* collect('hyperlink',sheet.hyperlinks,node=>fields(node,['reference','location']));
      if(!formulasOnly){
        yield* collect('note',sheet.comments,node=>fields(node,['reference']));
        yield* collect('thread',sheet.threadedComments,node=>fields(node,['reference']));
        yield* collect('watch',sheet.cellWatches,node=>fields(node,['reference']));
        yield* collect('protected',sheet.protectedRanges,node=>fields(node,['ranges']));
      }
      yield* collect('sparkline',sheet.sparklines,node=>fields(node,['targetCell','dataFormula']));
      if(!formulasOnly){
        yield* collect('ignored-errors',sheet.ignoredErrors,node=>fields(node,['ranges']));
        yield* collect('row-break',sheet.rowBreaks?.breaks,node=>fields(node,['position','min','max']));
        yield* collect('column-break',sheet.columnBreaks?.breaks,node=>fields(node,['position','min','max']));
      }
      for (const [i,group] of (sheet.sparklineGroups??[]).entries()) {
        if (group.dateAxisFormula) yield owner('sparkline-axis',String(i),group,fields(group,['dateAxisFormula']));
      }
      if (sheet.autoFilter) yield owner('filter','0',sheet.autoFilter,fields(sheet.autoFilter,['reference','range']));
      for (const [i,table] of (sheet.tables??[]).entries()) {
        yield owner('table',String(i),table,{reference:typeof table.range==='object'?table.range.reference:table.range??table.reference,
          filter:(typeof table.autoFilter==='object'?table.autoFilter?.reference:undefined) ?? table.filter?.reference},table.partPath);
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
    }
    for (const [index,drawing] of (sheet.drawings??[]).entries()) {
      const slot=String(drawing.numericId ?? index);
      yield owner('anchor',slot,drawing,{kind:drawing.kind,anchor:drawing.anchor,policy:drawing.anchorSource?.editAs},drawing.drawingPartPath);
      if (drawing.control) yield owner('control',slot,drawing,fields(drawing.control,['linkedCell','inputRange','textSource','groupLink']),drawing.control.propertyPartPath??drawing.drawingPartPath);
      const title=drawing.chart && 'titleSource' in drawing.chart ? drawing.chart.titleSource : undefined;
      if (title && typeof title==='object' && 'formula' in title && typeof title.formula==='string' && title.formula)
        yield owner('chart-title',slot,drawing,{titleFormula:title.formula},drawing.chartPartPath);
      for (const [i,plot] of (drawing.chart?.plots??[]).entries()) {
        for (const [j,series] of (plot.series??[]).entries()) {
          const address:Record<string,string>={};
          const field=(key:string):key is keyof typeof series=>Object.hasOwn(series,key);
          for(const key of Object.keys(series).filter(field)) {
            const value=series[key];
            if(/Formula$/u.test(key) && typeof value==='string')address[key]=value;
          }
          yield owner('chart-series',slot+'.'+i+'.'+j,drawing,address,drawing.chartPartPath);
        }
      }
    }
  }
}

// These are lexical findings on the current AST, independent of the last
// calculation and of cached values in chart parts. Do not expose path names,
// formulas, validation messages or any other workbook text in the report.
export function* formulaReferenceFindings(ast:ReferenceAst,selected?:string) {
  const sheets=new Set<string>(ast.workbook.sheets.map((s)=>s.name.toLocaleLowerCase('und')));
  function* inspect(host:Owner,field:string,text:string,component?:number) {
    if (!text.includes('!') && !text.includes('[')) return;
    let tokens:ReturnType<typeof tokenizeXlsxFormula>;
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
      if(field==='formulas'&&isList(value)){
        for (const [i,text] of value.entries()) if(typeof text==='string')yield* inspect(host,field,text,i);
      } else if (/formula[12]?$|^(?:location|inputRange|linkedCell|groupLink|textSource)$/iu.test(field)) {
        const text=typeof value==='string'?value:value&&typeof value==='object'&&'text' in value?value.text:undefined;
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

export function referenceChanges(before:ReferenceAst,after:ReferenceAst) {
  const key=(item:Owner)=>JSON.stringify([item.sheetId,item.partPath,item.kind,item.slot]);
  const original=new Map(Array.from(referenceOwners(before),r=>[key(r),r]));
  const changes: Array<Omit<Owner,'address'> & {before?:Address;after?:Address;cache?:string}>=[];
  for (const item of referenceOwners(after)) {
    const id=key(item), old=original.get(id);
    original.delete(id);
    if (isDeepStrictEqual(old?.address,item.address)) continue;
    const {address,...owner}=item;
    changes.push({...owner,...optionalField('before', old?.address),after:address,
      ...(item.kind==='chart-series' && {cache:'refresh-required'})});
  }
  for (const {address,...owner} of original.values()) changes.push({...owner,before:address});
  return Object.freeze(changes.map(change=>Object.freeze(change)));
}
