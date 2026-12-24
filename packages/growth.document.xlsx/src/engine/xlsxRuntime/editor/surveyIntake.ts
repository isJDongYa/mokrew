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
import { itemAt } from '@mokrew/contracts/field-values';
import { isList } from '../spreadsheet/array.js';
import { sheetColumn } from '@mokrew/document/sheet-layout';
import type { DocumentFields } from '@mokrew/contracts/document-engine';
import { readOoxmlArchive } from '@mokrew/document/opc/opc/package';
import type { SurveyBindings } from '../spreadsheet/surveyBindings.js';
import { parseXlsxWorkbookAst } from '../parser/workbook.js';
import { planXlsxRecordForm } from '../ast/recordForm.js';

type SurveyField = {index:number;label:string;target:string;required:boolean};
type Table = {partPath:string;displayName:string;range:string;columns:readonly {id:number;name:string;calculatedColumnFormula?:unknown}[]};
type Binding = {id:string;part:string;title:string;sheet:string;sheetId:string;table:Table;fields:SurveyField[]};
type SurveySheet = {name:string;tables?:readonly Table[];opaqueSource?:boolean;id:string};
type Workbook = {workbook?:{extensions?:{surveys?:SurveyBindings}};worksheets: ReadonlyMap<string,SurveySheet>};
type SourceCell = {row:number;column:number;content?: import('../spreadsheet/calculationTypes.js').CellContent};
type Response = {id:string;answers:string[];missing:string[]};

function knownSurveys(workbook:Workbook,sheetId:unknown) {
  const sources:Binding[]=[];
  if(typeof sheetId!=='string')return sources;
  const sheet=workbook.worksheets.get(sheetId);
  if(!sheet||sheet.opaqueSource)return sources;
  for(const survey of workbook.workbook?.extensions?.surveys?.items??[]){
    if(survey.sheetId!==sheetId)continue;
    const table=sheet.tables?.find(t=>t.partPath===survey.tablePart);
    if(!table)continue;
    const fields:SurveyField[]=[],seen=new Set<number>();
    for(const q of survey.questions){
      const column=table.columns[q.index];
      // Never silently drop a question or map two answers onto one column.
      if(!column||column.id!==q.binding||column.calculatedColumnFormula||seen.has(q.index))break;
      seen.add(q.index);
      fields.push({index:q.index,label:q.text??column.name,target:column.name,required:q.required});
    }
    if(fields.length===survey.questions.length)sources.push({id:survey.guid,part:survey.partPath,
      title:survey.title??table.displayName,sheet:sheet.name,sheetId,table,fields});
  }
  return sources;
}

function sourceRecords(base64:unknown, source:Binding): Response[] {
  if(typeof base64!=='string'||base64.length>27_962_028||! /^[A-Za-z0-9+/]*={0,2}$/u.test(base64))
    throw new Error('A valid authorized Forms workbook is required');
  const bytes=Buffer.from(base64,'base64');
  if(bytes.length>20*1024*1024) throw new Error('The exported Forms workbook must be at most 20 MiB');
  const incoming=parseXlsxWorkbookAst(readOoxmlArchive(bytes),'form-responses.xlsx');
  const byRow = (cells:readonly SourceCell[]) => Map.groupBy(cells,cell=>cell.row);
  const valueOf = (cell:SourceCell|undefined):string => {
    const value=cell?.content;
    if(value?.kind==='date') return value.iso??'';
    if(value?.kind==='sharedString' && value.index!==undefined) return incoming.sharedStrings[value.index]?.text??'';
    if(value?.kind==='inlineString') return xlsxInlineText(value.value)??'';
    if(value?.kind==='formulaString'||value?.kind==='number'||value?.kind==='boolean') return String(value.value??'');
    return '';
  };
  const normalize = (text:string) => text.trim().normalize('NFKC').toLocaleLowerCase('en-US');
  const worksheets = incoming.worksheets;
  for(const sheet of worksheets.values()) {
    if(sheet.opaqueSource) continue;
    const rows = byRow(sheet.cells);
    for(const [index,cells] of rows) {
      if(index>20) break;
      const headers=new Map(cells.map(cell=>[normalize(valueOf(cell)),cell.column]));
      const id=normalize(valueOf(cells.find(cell=>cell.column===1)));
      const columns=source.fields.map(field=>headers.get(normalize(field.label)));
      if(!['id','response id','响应 id','答卷编号'].includes(id)||columns.some(item=>item===undefined)) continue;
      if(new Set(columns).size!==columns.length) throw new Error('The Forms export contains ambiguous question headers');
      const responses:Response[] = [];
      const seen=new Set<string>();
      for(const [row,answersRow] of rows) {
        if(row<=index) continue;
        const id=valueOf(answersRow.find(cell=>cell.column===1)).trim();
        if(!id) continue;
        if(seen.has(id)) throw new Error('The Forms export contains duplicate response IDs');
        if(responses.length>=500) throw new Error('Select a Forms export with at most 500 responses');
        const answers=columns.map(column=>valueOf(answersRow.find(cell=>cell.column===column)));
        const missing=source.fields.flatMap((field,i)=>field.required&&!itemAt(answers, i).trim()?[field.label]:[]);
        responses.push({id,answers,missing});
        seen.add(id);
      }
      return responses;
    }
  }
  throw new Error('The response workbook does not match the registered form questions');
}

export function readXlsxSurveyIntake(workbook:Workbook,request:DocumentFields) {
  const candidates=knownSurveys(workbook,request.sheet);
  const view = (source:Binding) => ({id:source.id,part:source.part,title:source.title,sheet:source.sheet,
    sheetId:source.sheetId,table:source.table.displayName,range:source.table.range,fields:source.fields});
  if(request.action===undefined) return {sources:candidates.map(view)};
  const source=candidates.find(item=>item.part===request.part);
  if(!source) throw new Error('Select a survey registered on this worksheet');
  const responses=sourceRecords(request.base64,source);
  if(request.action==='responses') return {source:view(source),responses};
  const ids=request.responses;
  if(request.action!=='import-plan'||!isList(ids)||!ids.length||new Set(ids).size!==ids.length||ids.length>100)
    throw new Error('Select one to 100 complete form responses');
  const selected=responses.filter(item=>ids.includes(item.id));
  if(selected.length!==ids.length||selected.some(item=>item.missing.length)) throw new Error('An incomplete response cannot be imported');
  const form=planXlsxRecordForm(workbook as Parameters<typeof planXlsxRecordForm>[0],{sheetId:source.sheetId,range:source.table.range});
  if(form.blockers.length) throw new Error(form.blockers.join(' · '));
  const lookup=new Map(source.fields.map((field,index)=>[field.index,index]));
  const commands=selected.map((response,offset)=>({kind:'sheet.appendRecord',sheetId:source.sheetId,sheet:source.sheetId,range:source.table.range,
    destination:sheetColumn(form.range.start.column)+(form.row+offset), values:form.fields.filter(({type}:{type:string})=>type!=='calculated').map(({index})=>{
      const column=lookup.get(index);
      return column===undefined?'':response.answers[column]??'';
    })}));
  return {commands};
}
