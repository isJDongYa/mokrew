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
import { pivotContext, requirePivot } from './pivotPlans.js';
import type { SpreadsheetSnapshot } from './spreadsheetTypes.js';
import type { OoxmlArchiveEntries, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { readXlsxPartTree, writeXlsxPartTree } from '../opc/partTrees.js';
import '@mokrew/document/opc/opc/package';
import {
  childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute,
} from '@mokrew/document/opc/ooxml/xmlAst';
import { readXlsxTimelineDrawing } from '../ast/pivotMetadataView.js';
import { planXlsxPivotRevision } from '../ast/pivotRevision.js';
import { applyXlsxPivotRevisionParts } from './pivotDefinitionEditor.js';
import { XLSX_WORKSHEET_EXTENSION_X15_NAMESPACE as x15 } from './worksheetExtension.js';
import { timelineDay } from './timelineDate.js';
import { xlsxDateTimeToSerial } from './dateSerial.js';

type TimelineCommand={
  kind?:string;sheetId?:string;name?:string;cachePart?:string;start?:string;end?:string;
};

const filterName='MokrewTimelineRange';
const key=(local: string)=>ooxmlName('',local,'');
const get=(node: OoxmlXmlElement,local: string)=>getOoxmlAttribute(node,'',local);
const set=(node: OoxmlXmlElement,local: string,value: string)=>setOoxmlAttribute(node,key(local),String(value));
const same=(left:string,right:string)=>left.toLocaleLowerCase('und')===right.toLocaleLowerCase('und');

function readPart(entries: OoxmlArchiveEntries,part: string){
  const document=readXlsxPartTree(entries, part);
  const root=document.children.find(node=>node.kind==='element');
  if(!root)throw new Error('Missing native timeline XML part '+part);
  return {document,root};
}

function calendar(raw: string){
  if(typeof raw!=='string'||!/^\d{4}-\d{2}-\d{2}$/u.test(raw)) throw new Error('Choose valid dates for this timeline');
  const date=new Date(raw+'T00:00:00Z');
  if(!Number.isFinite(date.getTime())||date.toISOString().slice(0,10)!==raw||date.getUTCFullYear()<1900)
    throw new Error('Choose valid dates for this timeline');
  return {year:date.getUTCFullYear(),month:date.getUTCMonth()+1,day:date.getUTCDate()};
}

export function applyXlsxPivotTimeline(entries: Map<string, Uint8Array>,ast: SpreadsheetSnapshot,command: TimelineCommand){
  const {catalog,sheets}=pivotContext(ast);
  const sheet=command.sheetId===undefined?undefined:sheets.get(command.sheetId);
  const drawing=sheet&&readXlsxTimelineDrawing(catalog,sheet.partPath,command.name,ast.workbook.sheets);
  const control=drawing?.selectable&&drawing.cachePart===command.cachePart
    ? catalog?.pivotLinks?.timelines.find(item=>item.partPath===drawing.cachePart) : undefined;
  if(!catalog||!drawing||!sheet||sheet.protection?.sheet||!control?.bounds) throw new Error('This timeline is not available for range editing');
  // Select by the consumer's own shared item order. The separate
  // timeline cache can contain the same dates at different indices.
  const cache=catalog.pivotCacheDefinitions.find(item=>item.partPath===drawing.consumers[0]?.cachePart);
  const field=cache?.fields.find(item=>same(item.name,control.field));
  const reports=control.references.map(reference=>catalog.pivotTables.find(table=>{
    const owner=ast.workbook.sheets.find(item=>item.partPath===table.sourcePart);
    return owner?.sheetId===reference.sheetId&&same(table.name,reference.name);
  })).filter(report=>report!==undefined);
  const primary=reports[0];
  if(!cache||!field||!primary||reports.length!==control.references.length) throw new Error('The timeline references an unavailable PivotTable cache');
  if(command.start===undefined||command.end===undefined)throw new Error('Choose valid dates for this timeline');
  const firstDate=calendar(command.start);
  const lastDate=calendar(command.end);
  const {start,end}=command;
  const lower=timelineDay(control.bounds.start),upper=timelineDay(control.bounds.end);
  if(start>end||start<lower||end>upper)
    throw new Error('Select a contiguous range within the saved timeline bounds');
  const clear=start===lower&&end===upper;
  const dateSystem=ast.workbook.properties.dateSystem??'1900';
  const firstSerial=xlsxDateTimeToSerial(firstDate,dateSystem);
  const lastSerial=xlsxDateTimeToSerial({...lastDate,hour:23,minute:59,second:59,nanosecond:999_000_000},dateSystem);
  for(const report of reports){
    const {root}=readPart(entries,report.partPath);
    const ns=root.name.namespaceUri;
    const filters=firstOoxmlElement(root,ns,'filters');
    if(filters&&childOoxmlElements(filters,ns,'filter').some(item=>get(item,'name')!==filterName||Number(get(item,'fld'))!==field.index))
      throw new Error('The selected report has an independent advanced filter');
  }
  const destination=ast.workbook.sheets.find(item=>item.partPath===primary.sourcePart);
  const plan=planXlsxPivotRevision(ast,{...command,sheetId:requirePivot(destination).id,pivotId:primary.id},{
    cachePart:cache.partPath,controlPart:control.partPath,field:field.index,pivots:new Set(reports.map(item=>item.id)),
    axisSelections:new Map([[field.index,new Set(field.sharedItems.flatMap((value,index)=>{
      if(field.sharedItemTypes?.[index]!=='d')return [];
      const day=timelineDay(String(value));
      return day>=start&&day<=end?[index]:[];
    }))]]),
  });
  applyXlsxPivotRevisionParts(entries,plan);
  for(const report of reports) writeDateFilter(entries,report.partPath,field.index,firstSerial,lastSerial,clear);
  const {document,root}=readPart(entries,control.partPath);
  const state=requirePivot(firstOoxmlElement(root,x15,'state'));
  let selection=firstOoxmlElement(state,x15,'selection');
  if(clear){
    if(selection)state.children.splice(state.children.indexOf(selection),1);
    setOoxmlAttribute(state,key('singleRangeFilterState'),undefined);
    set(state,'filterType','unknown');
    writeXlsxPartTree(entries,control.partPath,document);
    return;
  }
  if(!selection)state.children.unshift(selection=ooxmlElement(ooxmlName(state.name.prefix,'selection',x15)));
  set(state,'singleRangeFilterState','1');
  set(state,'filterType','dateBetween');
  set(selection,'startDate',start===lower?control.bounds.start:start+'T00:00:00');
  set(selection,'endDate',end===upper?control.bounds.end:end+'T23:59:59.999');
  writeXlsxPartTree(entries, control.partPath, document);
}

function writeDateFilter(entries: Map<string, Uint8Array>,part: string,field: number,min: number,max: number,clear: boolean){
  const {document,root}=readPart(entries,part);
  const ns=root.name.namespaceUri;
  const create=(local: string,children: OoxmlXmlElement[]=[],attributes: Record<string,string|number>={})=>ooxmlElement(ooxmlName(root.name.prefix,local,ns),
    Object.entries(attributes).map(([name,value])=>({name:key(name),value:String(value)})),children);
  const comparisons=create('customFilters',[
    create('customFilter',[],{operator:'greaterThanOrEqual',val:min}),
    create('customFilter',[],{operator:'lessThanOrEqual',val:max}),
  ],{and:1});
  const filter=create('filter',[create('autoFilter',[create('filterColumn',[comparisons],{colId:0})],{ref:'A1'})],
    {fld:field,type:'dateBetween',id:0,name:filterName});
  const updated=create('filters',[filter],{count:1});
  const old=firstOoxmlElement(root,ns,'filters');
  if(clear){
    if(!old)return;
    root.children.splice(root.children.indexOf(old),1);
  }else if(old)root.children.splice(root.children.indexOf(old),1,updated);
  else {
    const after=new Set(['rowHierarchiesUsage','colHierarchiesUsage','extLst']);
    const at=root.children.findIndex(node=>node.kind==='element'&&node.name.namespaceUri===ns&&after.has(node.name.localName));
    root.children.splice(at<0?root.children.length:at,0,updated);
  }
  writeXlsxPartTree(entries, part, document);
}
