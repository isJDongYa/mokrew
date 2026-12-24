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
import { xlsxInlineText } from '../spreadsheet/richText.js';
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import {formulaProfile} from './profiles.js';
import {worksheetBranchRisk} from '../ast/worksheetBranches.js';
import type {XlsxPackageSource} from '../ast/packageSource.js';
import {pivotRisks,type PivotWorkbook} from './pivots.js';
import {analyzeFormulaCompatibility} from './formulas.js';
import {formulaText} from '../spreadsheet/formulaCalculation.js';

type FormulaCell={reference:string;row:number;column:number;formula?:{kind:string;text:string;role?:string};formulaMembership?:unknown;
  metadata?:{richValue?:{type?:string;localImage?:{partPath:string;contentType:string;alt?:string}}};
  content?: import('../spreadsheet/calculationTypes.js').CellContent};
type Workbook={source?:XlsxPackageSource;workbook:PivotWorkbook;
  sharedStrings:readonly {text?:string}[];worksheets:ReadonlyMap<string,{partPath?:string;cells:readonly FormulaCell[];opaqueSource?:unknown;
    reviewConversations?:readonly {reference?:string;messages:readonly {personId?:string}[]}[];
    protectedRanges?:readonly {securityDescriptors?:readonly string[]}[];
    protection?:{sheet?:boolean};cellPresentations?:ReadonlyMap<string,{resolvedStyle?:{protection?:{hidden?:boolean}}}>}>};
type Query={scope:string;offset?:number;limit?:number;scanLimit?:number;sheetId?:string};
export function compatibilityPage(ast:Workbook,query:Query,signal?:AbortSignal){
  const {scope,offset=0,limit=32,scanLimit=16384,sheetId,...other}=query;
  if(Object.keys(other).length||![offset,limit,scanLimit].every(Number.isSafeInteger)||offset<0||limit<1||limit>100||
    scanLimit<1||scanLimit>16384||sheetId!==undefined&&!ast.worksheets.has(sheetId))throw new TypeError('Invalid XLSX compatibility query');
  const items: Array<NonNullable<ReturnType<typeof worksheetBranchRisk>>
    | (ReturnType<typeof pivotRisks> extends Generator<infer T, void, void> ? T : never)
    | {sheetId:string;cell:string;kind?:string;source?:string;messages?:number;
      issues:readonly {risk:string;name?:string;severity?:string;reason?:string}[];unparsed?:boolean}>=[];
  let scanned=0,start=0,incomplete=false;
  for(const [id,sheet] of ast.worksheets){
    if(sheetId!==undefined&&sheetId!==id)continue;
    if(sheet.opaqueSource){incomplete=true;continue;}
    for(let i=Math.max(0,offset-start);i<sheet.cells.length;i++){
      if((scanned&255)===0)signal?.throwIfAborted();
      if(scanned>=scanLimit||items.length>=limit)
        return {scope,profile:formulaProfile,offset,items,scanned,incomplete,nextOffset:start+i,truncated:true,continuation:'cell-index'};
      const cell=itemAt(sheet.cells, i);
      scanned++;
      const f=cell.formula;
      const rich=cell.metadata?.richValue;
      if (rich?.type==='_localImage') {
        items.push({sheetId:id,cell:cell.reference,kind:'localImage' as const,
          issues:[{name:'_localImage',risk:'cell-image-loss',severity:'critical'}]});
        continue;
      }
      if(!f){
        const content=cell.content;
        const text=content?.kind==='sharedString'&&content.index!==undefined?ast.sharedStrings[content.index]?.text:
          content?.kind==='inlineString'? xlsxInlineText(content.value) : undefined;
        if(typeof text==='string'&&/^=(?:_xlfn\.)?RANK\.(?:AVG|EQ)\(/iu.test(text))
          items.push({sheetId:id,cell:cell.reference,issues:[{name:'RANK',risk:'formula-like-text',severity:'critical'}]});
        continue;
      }
      const hidden=(ref:string)=>sheet.protection?.sheet && sheet.cellPresentations?.get(ref)?.resolvedStyle?.protection?.hidden;
      if(hidden(cell.reference)){incomplete=true;continue;}
      const source=formulaText(cell)??f.text;
      const info=analyzeFormulaCompatibility(source);
      if(!info.issues.length&&!info.unparsed)continue;
      items.push({sheetId:id,cell:cell.reference,source,kind:f.kind,issues:info.issues,...optionalField('unparsed', info.unparsed)});
    }
    start+=sheet.cells.length;
    // A comment can be anchored to an empty cell with no <c>. Give each
    // conversation its own position in the scan, including across page breaks.
    const threads=sheet.reviewConversations??[];
    for(let i=Math.max(0,offset-start);i<threads.length;i++){
      signal?.throwIfAborted();
      if(scanned>=scanLimit||items.length>=limit)
        return {scope,profile:formulaProfile,offset,items,scanned,incomplete,nextOffset:start+i,truncated:true,continuation:'cell-index'};
      const thread=itemAt(threads, i);
      scanned++;
      items.push({sheetId:id,cell:thread.reference??'',kind:'threadedComment',messages:thread.messages.length,
        issues:[{risk:'thread-loss',reason:'threaded-comments'}]});
    }
    start+=threads.length;
    const grid=worksheetBranchRisk(sheet.partPath?ast.source?.xmlParts.get(sheet.partPath):undefined,id,sheet.cells);
    if(grid){
      if(start>=offset){
        if(scanned>=scanLimit||items.length>=limit)
          return {scope,profile:formulaProfile,offset,items,scanned,incomplete,nextOffset:start,truncated:true,continuation:'cell-index'};
        items.push(grid);
        scanned++;
      }
      start++;
    }
  }
  for(const issue of pivotRisks(ast.workbook,sheetId,signal)){
    if(start<offset){start++;continue;}
    if(scanned>=scanLimit||items.length>=limit)
      return {scope,profile:formulaProfile,offset,items,scanned,incomplete,nextOffset:start,truncated:true,continuation:'cell-index'};
    items.push(issue);
    scanned++;
    start++;
  }
  return {scope,profile:formulaProfile,offset,items,scanned,incomplete,truncated:false};
}

// Only an explicit inspection scans the complete workbook. The result contains
// observations about the source, never edits or a second workbook.
export function compatibilitySummary(ast:Workbook,signal?:AbortSignal){
  let offset=0,total=0,scanned=0,incomplete=false,cellImages=0;
  let readsFormula=false,threadCount=0,messageCount=0;
  const affected=new Set<string>(),slicers=new Set<string>(),charts=new Set<string>();
  const pivotExamples:{sheetId:string;cell:string;field:string}[]=[];
  let timelineCount=0;
  const worksheetBranches:NonNullable<ReturnType<typeof worksheetBranchRisk>>[]=[];
  const threadExamples:{sheetId:string;cell:string}[]=[];
  const examples:{sheetId:string;cell:string;risks:string[]}[]=[];
  do {
    const page=compatibilityPage(ast,{scope:'compatibility',offset,limit:100},signal);
    scanned+=page.scanned;
    incomplete||=page.incomplete;
    for(const entry of page.items){
      total++;
      const risks=entry.issues.map(issue=>issue.risk);
      readsFormula ||= risks.includes('formula-spelling') || !!('unparsed' in entry && entry.unparsed);
      if(examples.length<32)examples.push({sheetId:entry.sheetId,cell:entry.cell,risks});
      if ('reports' in entry && entry.kind==='pivotTimeline'){
        timelineCount++;
        for(const report of entry.reports)affected.add(report.id);
        for(const part of entry.slicers)slicers.add(part);
        for(const part of entry.charts)charts.add(part);
        if(pivotExamples.length<12)pivotExamples.push({sheetId:entry.sheetId,cell:entry.cell,field:entry.field});
      } else if (entry.kind==='threadedComment' && typeof entry.messages==='number') {
        threadCount++;
        messageCount+=entry.messages;
        if(threadExamples.length<12)threadExamples.push({sheetId:entry.sheetId,cell:entry.cell});
      } else if ('singlePayload' in entry) {
        worksheetBranches.push(entry);
      } else if (entry.kind==='localImage')cellImages++;
    }
    offset=page.nextOffset??-1;
  } while(offset>=0);
  const authors=new Set<string>();
  if(threadCount)for(const sheet of ast.worksheets.values())for(const thread of sheet.reviewConversations??[]){
    signal?.throwIfAborted();
    for(const message of thread.messages)if(message.personId)authors.add(message.personId.toUpperCase());
  }
  return {profile:formulaProfile,total,scanned,incomplete,readsFormula,examples,
    ...(timelineCount>0 && {pivotLoss:{timelineCaches:timelineCount,reports:affected.size,
      slicers:slicers.size,charts:charts.size,examples:pivotExamples}}),
    ...(threadCount>0 && {threadLoss:{threads:threadCount,messages:messageCount,authors:authors.size,examples:threadExamples}}),
    ...(worksheetBranches.length && {worksheetOrigins:worksheetBranches.map(({sheetId,partPath,singlePayload,origins})=>
      ({sheetId,partPath,singlePayload,origins})),worksheetData:{sheets:worksheetBranches.length,
      cells:worksheetBranches.reduce((n,grid)=>n+grid.cellCount,0),
      protectedSheets:worksheetBranches.filter(grid=>ast.worksheets.get(grid.sheetId)?.protectedRanges?.some(
        range=>range.securityDescriptors?.length)).length,
      complex:worksheetBranches.filter(grid=>!grid.singlePayload).length}}),
    ...(cellImages && {cellImages})};
}
