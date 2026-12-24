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
import { itemAt } from '@mokrew/contracts/field-values';
import type { PivotRevision } from '../spreadsheet/pivotPlans.js';
import { sheetRange } from '@mokrew/document/sheet-layout';
import type { XlsxReadAst, Worksheet } from './agentView.js';
import { scalarValue } from './cellDisplay.js';
import { cellOffset } from './gridIndex.js';
import { chartSourceRange } from '../spreadsheet/chartSourceRange.js';
import { effectivePivotSource } from './pivotSourceRange.js';
import { planXlsxPivotRevision } from './pivotRevision.js';
import { applyXlsxPivotRevisionParts } from '../spreadsheet/pivotDefinitionEditor.js';
import { removeCleanAssertion } from '../spreadsheet/pivotRefreshSettings.js';

type Source = {sheetName?:unknown; reference?:unknown; definedName?:unknown};
type Area = NonNullable<ReturnType<typeof sheetRange>>;
type Selection = {sheet:Worksheet; area:Area};
type Update = {partPath:string; clean:boolean; command?:{kind:'sheet.refreshPivotCache';sheetId:string;pivotId:string}};

function localRange(ast:XlsxReadAst,source:Source):Selection|undefined {
  const sheets = [...ast.worksheets.values()];
  const sheet = sheets.find(s=>s.name===source.sheetName);
  if (typeof source.definedName==='string') {
    const key = source.definedName.toLowerCase();
    for (const owner of sheets) {
      if (sheet && sheet!==owner) continue;
      const table = owner.tables?.find(t=>[t.name,t.displayName].some(n=>typeof n==='string'&&n.toLowerCase()===key));
      const ref = table?.reference;
      const area = typeof ref==='string' && sheetRange(ref);
      if (area) return {sheet:owner,area};
    }
    const area = chartSourceRange(ast.workbook,sheet?.id??'',source.definedName);
    const owner = area?.sheet?sheets.find(s=>s.name===area.sheet):sheet;
    if (area && owner) return {sheet:owner,area};
  }
  const area = typeof source.reference==='string' && sheetRange(source.reference);
  if (sheet && area) return {sheet,area};
  return undefined;
}

// Compare sparse, effective values in the affected rectangle. Comments,
// formatting and changes beyond the last source row do not dirty a cache.
function *values(ast:XlsxReadAst,{sheet,area}:Selection) {
  const {start,end}=area;
  for(let i=cellOffset(sheet.cells,start);i<sheet.cells.length;i++){
    const cell=itemAt(sheet.cells, i);
    if(cell.row>end.row)break;
    if(cell.column<start.column||cell.column>end.column)continue;
    const value=scalarValue(cell,ast.sharedStrings);
    if(value===null&&!cell.formula)continue;
    const kind=cell.content?.kind;
    yield [cell.row,cell.column,kind==='error'||kind==='date'?kind:typeof value,value,cell.formula?.text] as const;
  }
}

function changed(before:XlsxReadAst,after:XlsxReadAst,a?:Selection,b?:Selection) {
  if(!a||!b)return a!==b;
  const x=a.area,y=b.area;
  if(a.sheet.id!==b.sheet.id || x.start.row!==y.start.row || x.start.column!==y.start.column ||
     x.end.row!==y.end.row || x.end.column!==y.end.column)return true;
  if(a.sheet.cells===b.sheet.cells&&before.sharedStrings===after.sharedStrings)return false;
  if(a.sheet.opaqueSource||b.sheet.opaqueSource||a.sheet.pages||b.sheet.pages)return true;
  const prev=values(before,a),next=values(after,b);
  for(;;) {
    const left=prev.next(),right=next.next();
    if(left.done||right.done)return left.done!==right.done;
    const prior=left.value,current=right.value;
    if(prior.some((value,index)=>value!==current[index]))return true;
  }
}

export function changedLocalPivots(before:XlsxReadAst,after:XlsxReadAst) {
  const updates:Update[]=[];
  const data=after.workbook.advancedData;
  if(!data?.pivotCacheDefinitions?.length)return updates;
  for(const item of after.workbook.extensions?.sources?.items??[]){
    if(item.kind!=='pivot-cache-refresh'||!item.autoRefresh&&!item.dataSourceClean)continue;
    const {partPath}=item;
    const cache=data.pivotCacheDefinitions.find(c=>c.partPath===partPath);
    const old=before.workbook.advancedData?.pivotCacheDefinitions?.find(c=>c.partPath===partPath);
    const source=cache&&effectivePivotSource(after,cache);
    if(!source&&cache?.dynamicSource&&item.dataSourceClean===true&&(
       [...after.worksheets].some(([id,sheet])=>before.worksheets.get(id)?.cells!==sheet.cells)||
       before.workbook.definedNames!==after.workbook.definedNames))
      updates.push({partPath,clean:true});
    if(!old||!cache||!source||source.kind!=='worksheet'||source.relationshipId!==undefined||source.connectionId!==undefined)continue;
    const prior=effectivePivotSource(before,old);
    const a=prior&&localRange(before,prior),b=localRange(after,source);
    if(!changed(before,after,a,b))continue;
    const update:Update={partPath,clean:item.dataSourceClean===true};
    if(item.autoRefresh&&b&&!b.sheet.opaqueSource&&!b.sheet.pages&&source.reference&&!source.definedName){
      const table=data.pivotTables?.find(t=>t.cacheId===cache.cacheId&&(!t.cachePartPath||t.cachePartPath===partPath));
      const owner=table&&after.workbook.sheets.find(s=>s.partPath===table.sourcePart);
      if(table&&owner)update.command={kind:'sheet.refreshPivotCache',sheetId:owner.id,pivotId:table.id};
    }
    if(update.command||update.clean)updates.push(update);
  }
  return updates;
}

// Reuse the manual planner, including its protection, linked-control, layout
// and source-size checks. An unsupported local layout stays readable and
// loses only its old sync assertion. Never invoke a connection or provider.
export function applyLocalPivotUpdate(entries:Map<string,Uint8Array>,ast:import('../spreadsheet/spreadsheetTypes.js').SpreadsheetSnapshot,update:Update) {
  let plan: PivotRevision | undefined;
  if(update.command){
    try{plan=planXlsxPivotRevision(ast,update.command,undefined)}
    catch(error){
      if(!(error instanceof Error)||error.constructor!==Error||error.name==='AbortError')throw error;
    }
  }
  if(plan && plan.cache.partPath===update.partPath)applyXlsxPivotRevisionParts(entries,plan);
  else if(update.clean)removeCleanAssertion(entries,update.partPath);
}
