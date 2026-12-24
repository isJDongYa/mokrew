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
import type { PivotDefinitionEdit, PivotValue, ReportCell } from './gridEdits.js';
import type { PivotTable, PivotCache } from './advancedData.js';
import { isList } from './array.js';
import { pivotContext, requirePivot, pivotStructureReference, type PivotDraft, type PivotGrouping, type PivotRevision, type PivotPresentation } from './pivotPlans.js';
import type { SpreadsheetSnapshot, ToolSheet } from './spreadsheetTypes.js';
import type { OoxmlArchiveEntries, OoxmlXmlElement, OoxmlXmlNode, XlsxCellReference } from '@mokrew/document/opc/ooxml/index';
import { readXlsxPackageGraph, readXlsxPartTree, writeXlsxPartTree, writeXlsxTemplatePart, xlsxPartDrafts } from '../opc/partTrees.js';
import { posix as path } from 'node:path';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName, parseOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { formatXlsxCellReference,parseXlsxCellRangeReference } from './cellReference.js';
import {applyXlsxRangeMove,xlsxRangeMoveBounds} from './rangeMove.js';
import { applyXlsxNativeReportCellWrites } from './analysisReportEditor.js';
import { invalidateXlsxCalculationChain } from './calculationChain.js';
import { compilePivotExpression } from '../ast/pivotExpression.js';
import { pivotCalculations } from '../ast/pivotMetadataView.js';
import { assertPivotWrites, pivotLocked } from '../ast/protectionView.js';
import { cacheBlocked, reportBlocked, setPivotViewOptions, unsupportedRefresh } from './pivotVersionSettings.js';
import { inspectXlsxPackage } from './package.js';

type Definition = PivotDraft & {location:string;presentation?:PivotPresentation;table?:PivotTable};
type PivotEdit = Parameters<typeof setPivotViewOptions>[1] & {
  kind?:string;sheetId?:string;pivotId?:string;destination?:string;destinationSheet?:string;name?:string;
  remove?:boolean;clear?:boolean;showDrill?:boolean;showHeaders?:boolean;showDataTips?:boolean;
  preserveFormatting?:boolean;enableDrill?:boolean;mode?:string;order?:number[];formula?:string;
};
type Calculation = {name:string;formula:string;index:number};
type CalculationEdit = {
  mode:'field'|'item'|'order';added:boolean;order?:number[];name:string;formula:string;
  old?:Calculation;row:number;reference:string;
};

const content='application/vnd.openxmlformats-officedocument.spreadsheetml.';
const xmlns='http://www.w3.org/2000/xmlns/';
const xml=(value:string|number|boolean|undefined)=>String(value).replace(/[&<>"'\t\r\n]/gu,character=>({
  '&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&apos;','\t':'&#9;','\r':'&#13;','\n':'&#10;',
})[character]??character);
const decl='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const itemKey=(item: PivotValue)=>JSON.stringify([item.kind,item.kind==='error'?item.code:item.kind==='blank'?null:item.value]);

export function xlsxPivotPartPaths(workbookPart: string,cacheId: number | undefined) {
  const folder=path.dirname(workbookPart);
  return {
    tablePart:path.join(folder,'pivotTables','mokrewPivot'+cacheId+'.xml'),
    cachePart:path.join(folder,'pivotCache','mokrewCache'+cacheId+'.xml'),
    recordsPart:path.join(folder,'pivotCache','mokrewRecords'+cacheId+'.xml'),
  };
}

type PendingDefinition=Partial<Omit<PivotDefinitionEdit,'kind'>> & {kind?:string};
function completeDefinition(edit:PendingDefinition):edit is PivotDefinitionEdit {
  const validIndex=(index?:number|null)=>index===null||typeof index==='number'&&Number.isSafeInteger(index)&&index>=0;
  return edit.kind==='sheet.addPivotDefinition'&&typeof edit.sheetId==='string'&&typeof edit.destinationPart==='string'
    &&typeof edit.name==='string'&&typeof edit.cacheId==='number'&&typeof edit.location==='string'
    &&validIndex(edit.rowField)&&validIndex(edit.columnField)&&validIndex(edit.valueField)
    &&typeof edit.subtotal==='string'&&typeof edit.fieldCaption==='string'&&typeof edit.dataCaption==='string'
    &&isList(edit.headers)&&isList(edit.records)&&isList(edit.shared);
}

export function applyXlsxPivotDefinition(entries:Map<string,Uint8Array>,edit:PendingDefinition) {
  if(!completeDefinition(edit))throw new Error('The stored PivotTable definition is incomplete.');
  writeDefinition(entries,edit);
}

function writeDefinition(entries: Map<string, Uint8Array>,edit: Definition & {destinationPart:string},existingTable?: string) {
  const {profile,parts}=inspectXlsxPackage(entries);
  const workbookPart=parts.workbook;
  const {tablePart,cachePart,recordsPart}=xlsxPivotPartPaths(workbookPart,edit.cacheId);
  if([tablePart,cachePart,recordsPart].some(part=>entries.has(part))) throw new Error('A pivot package part already uses this identifier');
  const {spreadsheetml:ns, relationshipAttributes:relations,documentRelationships:relationTypes}=profile;
  const model=readXlsxPackageGraph(entries);
  const idFor=(part: string)=>{
    const taken=new Set(model.relationshipSets.find(set=>set.sourcePart===part)?.relationships.map(item=>item.id));
    let index=1;
    while(taken.has('rId'+index)) index+=1;
    return 'rId'+index;
  };
  const addRelation=(from: string,to: string,type: string,id: string)=>updateOoxmlRelationships(entries,from,{
    upsert:[{id,type:relationTypes+'/'+type,target:path.relative(path.dirname(from),to),targetMode:'Internal'}],
  }, xlsxPartDrafts(entries));
  const workbookLink=idFor(workbookPart);
  writeXlsxTemplatePart(entries,cachePart,cacheDefinition(edit,ns,relations));
  writeXlsxTemplatePart(entries,recordsPart,cacheRecords(edit,ns));
  if(!existingTable)writeXlsxTemplatePart(entries,tablePart,pivotDefinition(edit,ns));
  addRelation(workbookPart,cachePart,'pivotCacheDefinition',workbookLink);
  if(!existingTable)addRelation(edit.destinationPart,tablePart,'pivotTable',idFor(edit.destinationPart));
  addRelation(cachePart,recordsPart,'pivotCacheRecords','rId1');
  if(existingTable){
    const link=model.relationshipSets.find(set=>set.sourcePart===existingTable)?.relationships
      .find(rel=>rel.type.endsWith('/pivotCacheDefinition'));
    if(!link)throw new Error('无法定位原透视缓存连接。');
    addRelation(existingTable,cachePart,'pivotCacheDefinition',link.id);
  }else addRelation(tablePart,cachePart,'pivotCacheDefinition','rId1');
  updateOoxmlContentTypes(entries,{overrides:{
    [cachePart]:content+'pivotCacheDefinition+xml',[recordsPart]:content+'pivotCacheRecords+xml',...(!existingTable?{[tablePart]:content+'pivotTable+xml'}:{}),
  }}, xlsxPartDrafts(entries));
  const document=readXlsxPartTree(entries, workbookPart);
  const root=requirePivot(document.children.find(node=>node.kind==='element'));
  let container=firstOoxmlElement(root,ns,'pivotCaches');
  if(!container) {
    container=ooxmlElement(ooxmlName(root.name.prefix,'pivotCaches',ns));
    const later=new Set(['smartTagPr','smartTagTypes','webPublishing','fileRecoveryPr','webPublishObjects','extLst']);
    const insertion=root.children.findIndex(node=>node.kind==='element' && node.name.namespaceUri===ns && later.has(node.name.localName));
    root.children.splice(insertion<0 ? root.children.length : insertion,0,container);
  }
  const declaration=ooxmlElement(ooxmlName(container.name.prefix,'pivotCache',ns),[
    {name:ooxmlName('','cacheId',''),value:String(edit.cacheId)},
    {name:ooxmlName('xmlns','echoPivotRel',xmlns),value:relations},
    {name:ooxmlName('echoPivotRel','id',relations),value:workbookLink},
  ]);
  container.children.push(declaration);
  writeXlsxPartTree(entries, workbookPart, document);
}

function pivotValue(value: PivotValue) {
  if(value.kind==='blank') return '<m/>';
  const kind=({text:'s',number:'n',boolean:'b',error:'e',date:'d'})[value.kind];
  if(!kind) throw new Error('Unsupported cell value in the pivot cache');
  const raw=value.kind==='error' ? value.code : value.kind==='boolean' ? Number(value.value) : value.value;
  return '<'+kind+' v="'+xml(raw)+'"/>';
}
function sharedItems(values: readonly PivotValue[]) {
  if(!values.length) return '';
  const types=new Set(values.map(value=>value.kind));
  const attrs=[
    ['containsSemiMixedTypes',Number(types.has('text') || types.has('boolean') || types.has('error') || types.has('blank'))],
    ['containsString',Number(types.has('text'))],['containsBlank',Number(types.has('blank'))],
    ...(types.has('date')?[['containsDate',1],['containsNonDate',Number(types.size>1)]]:[]),
    ['containsNumber',Number(types.has('number'))],
    ['containsInteger',Number(types.has('number') && values.filter(value=>value.kind==='number').every(value=>Number.isInteger(value.value)))],
  ].map(([name,value])=>' '+name+'="'+value+'"').join('');
  return '<sharedItems count="'+values.length+'"'+attrs+'>'+values.map(pivotValue).join('')+'</sharedItems>';
}
function cacheDefinition(edit: Definition,ns: string,relations: string) {
  const source=edit.queryConnectionId!==undefined
    ?'<cacheSource type="external" connectionId="'+xml(edit.queryConnectionId)+'"/>'
    :edit.sourceTableName?'<cacheSource type="worksheet"><worksheetSource name="'+xml(edit.sourceTableName)+'"/></cacheSource>'
    :'<cacheSource type="worksheet"><worksheetSource sheet="'+xml(edit.sourceSheet)+'" ref="'+xml(edit.sourceRange)+'"/></cacheSource>';
  return decl+'<pivotCacheDefinition xmlns="'+ns+'" xmlns:r="'+relations+'" r:id="rId1" recordCount="'+edit.records.length+
    '" createdVersion="3" refreshedVersion="3" minRefreshableVersion="3" saveData="1">'+
    source+
    '<cacheFields count="'+edit.headers.length+'">'+edit.headers.map((name: string,index: number)=>'<cacheField name="'+xml(name)+'" numFmtId="0">'+
      sharedItems(requirePivot(edit.shared[index]))+dateGroup(edit.grouping,index,requirePivot(edit.shared[index]))+'</cacheField>').join('')+'</cacheFields></pivotCacheDefinition>';
}
function dateGroup(group:PivotGrouping|undefined,index:number,shared:readonly PivotValue[]) {
  if(group?.field!==index) return '';
  if(group.unit==='selection'||group.unit==='range'){
    const spec=group.unit==='selection'?'<discretePr count="'+shared.length+'">'+shared.map(v=>'<x v="'+group.position(group.label(v))+'"/>').join('')+'</discretePr>':
      '<rangePr groupBy="range" autoStart="0" autoEnd="0" startNum="'+group.start+'" endNum="'+group.end+'" groupInterval="'+group.interval+'"/>';
    return '<fieldGroup base="'+index+'">'+spec+'<groupItems count="'+group.labels.length+'">'+group.labels.map((value: string)=>pivotValue({kind:'text' as const,value})).join('')+'</groupItems></fieldGroup>';
  }
  return '<fieldGroup base="'+index+'"><rangePr groupBy="'+group.unit+'" startDate="'+xml(group.start)+'" endDate="'+xml(group.end)+'"/>'+
    '<groupItems count="'+group.labels.length+'">'+group.labels.map((value: string)=>pivotValue({kind:'text' as const,value})).join('')+'</groupItems></fieldGroup>';
}
function cacheRecords(edit: Definition,ns: string) {
  const indices=edit.shared.map(items=>new Map(items.map((item,index)=>[itemKey(item),index])));
  const records=edit.records.map(row=>'<r>'+row.map((value,index)=>{
    const shared=requirePivot(indices[index]);
    return shared.size ? '<x v="'+requirePivot(shared.get(itemKey(value)))+'"/>' : pivotValue(value);
  }).join('')+'</r>');
  return decl+'<pivotCacheRecords xmlns="'+ns+'" count="'+edit.records.length+'">'+records.join('')+'</pivotCacheRecords>';
}
function axisCacheIndexes(edit:Definition,index:number) {
  return edit.axisCacheIndexes?.[index]??requirePivot(edit.shared[index]).map((_,item)=>item);
}
function axisItems(edit:Definition,index:number|null,prefix:string) {
  if(index===null) return '';
  const items=axisCacheIndexes(edit,index);
  const space=prefix==='row'&&edit.presentation?.insertBlankRow&&(edit.presentation?.insertPageBreak||(edit.table?.rowAxis.fields.length??0)>1);
  const lines=items.flatMap((_,item)=>[
    ...(space && item ? ['<i t="blank"><x/></i>'] : []),
    '<i><x'+(item ? ' v="'+item+'"' : '')+'/></i>',
  ]);
  if ((prefix==='row'?edit.presentation?.columnGrandTotals:edit.presentation?.rowGrandTotals)!==false)lines.push('<i t="grand"><x/></i>');
  return '<'+prefix+'Fields count="1"><field x="'+index+'"/></'+prefix+'Fields><'+prefix+'Items count="'+lines.length+'">'+
    lines.join('')+'</'+prefix+'Items>';
}
function pivotDefinition(edit: Definition,ns: string) {
  const fields=edit.headers.map((_,index)=>{
    if(index===edit.queryPage?.filter){
      const {members,hidden}=edit.queryPage;
      return '<pivotField axis="axisPage" compact="0" showAll="0"'+(hidden.size?' multipleItemSelectionAllowed="1"':'')+
        '><items count="'+(members.length+1)+'">'+members.map(i=>'<item x="'+i+'"'+(hidden.has(i)?' h="1"':'')+'/>').join('')+
        '<item t="default"/></items></pivotField>';
    }
    const axis=index===edit.rowField?'axisRow':index===edit.columnField?'axisCol':index===edit.presentation?.filter?'axisPage':'';
    const atoms=axis ? ' axis="'+axis+'" defaultSubtotal="0"' : (index===edit.valueField ? ' dataField="1"' : '');
    const members=axis?[...axisCacheIndexes(edit,index),...(edit.unusedAxisMembers?.[index]??[])]:[];
    const hidden=edit.hiddenAxisMembers?.[index]??[];
    const items=axis ? '<items count="'+(members.length+hidden.length)+'">'+members.map(item=>'<item x="'+item+'"/>').join('')+
      hidden.map(item=>'<item x="'+item+'" h="1"/>').join('')+'</items>' : '';
    return '<pivotField compact="0" showAll="0"'+atoms+'>'+items+'</pivotField>';
  }).join('');
  const twoAxes=edit.columnField!==null;
  const query=edit.queryConnectionId!==undefined;
  const layout=query?'outline="1" outlineData="1" indent="0"':'outline="0" outlineData="0"';
  const style=query?'PivotStylePreset2_Accent1':'PivotStyleLight16';
  const defaultColumns=twoAxes || edit.rowField===null ? '' : '<colItems count="1"><i t="data"><x/></i></colItems>';
  return decl+'<pivotTableDefinition xmlns="'+ns+'" name="'+xml(edit.name)+'" cacheId="'+edit.cacheId+'" dataCaption="'+xml(edit.dataCaption)+
    '" grandTotalCaption="'+(query?'总计':'Grand Total')+'" showDrill="1" compact="0" compactData="0" '+layout+' rowGrandTotals="1" colGrandTotals="1" createdVersion="3" updatedVersion="3">'+
    '<location ref="'+xml(edit.location)+'" firstHeaderRow="'+Number(query||twoAxes)+'" firstDataRow="'+(twoAxes&&edit.rowField!==null?2:1)+'" firstDataCol="'+Number(edit.rowField!==null)+'"/>'+
    '<pivotFields count="'+edit.headers.length+'">'+fields+'</pivotFields>'+
    axisItems(edit,edit.rowField,'row')+axisItems(edit,edit.columnField,'col')+defaultColumns+
    (edit.queryPage?.filter!=null?'<pageFields count="1"><pageField fld="'+edit.queryPage.filter+'"/></pageFields>':'')+
    (edit.presentation?.filter!=null?'<pageFields count="1"><pageField fld="'+edit.presentation.filter+'" hier="-1"'+
      (edit.presentation.selected!=null?' item="'+edit.presentation.selected+'"':'')+'/></pageFields>':'')+
    (edit.valueField===null?'':'<dataFields count="1"><dataField name="'+xml(edit.fieldCaption)+'" fld="'+edit.valueField+'" subtotal="'+edit.subtotal+'" numFmtId="0"/></dataFields>')+
    '<pivotTableStyleInfo name="'+style+'" showRowHeaders="1" showColHeaders="1"'+(edit.queryConnectionId!==undefined?'':' showLastColumn="1"')+'/></pivotTableDefinition>';
}

function sourceTree(entries: OoxmlArchiveEntries,part: string) {
  const document=readXlsxPartTree(entries, part);
  const root=document.children.find(node=>node.kind==='element');
  if(!root) throw new Error('Missing XLSX pivot part '+part);
  return {document,root};
}

function nativeChildren(parent: OoxmlXmlElement,children: OoxmlXmlElement[]) {
  const ns=parent.name.namespaceUri;
  function rebase(node: OoxmlXmlNode): OoxmlXmlNode {
    if(node.kind!=='element') return node;
    return {...node,name:node.name.namespaceUri===ns?ooxmlName(parent.name.prefix,node.name.localName,ns):node.name,
      children:node.children.map(rebase)};
  }
  return children.map(rebase);
}

function writePivotControlRefresh(entries: Map<string, Uint8Array>,updates: NonNullable<PivotRevision['controlUpdates']>) {
  for(const {control,selection,bounds,ordinals} of updates) {
    const {document,root}=sourceTree(entries,control.partPath);
    const ns=root.name.namespaceUri;
    const child=(parent: OoxmlXmlElement | undefined,local: string)=>parent&&firstOoxmlElement(parent,ns,local);
    const attr=(local: string)=>ooxmlName('',local,'');
    if(bounds) {
      if(control.bounds?.start===bounds.start&&control.bounds.end===bounds.end)continue;
      const node=child(child(root,'state'),'bounds');
      if(!node)throw new Error('时间线缺少日期边界。');
      setOoxmlAttribute(node,attr('startDate'),bounds.start);
      setOoxmlAttribute(node,attr('endDate'),bounds.end);
    }else{
      if(!ordinals||!control.items||!selection)throw new Error('切片器与透视缓存的成员不一致。');
      if(ordinals.length===control.items.length&&ordinals.every((old,i)=>old===i))continue;
      const list=requirePivot(child(child(child(root,'data'),'tabular'),'items'));
      const previous=childOoxmlElements(list,ns,'i');
      const oldByIndex=new Map(previous.map(item=>[Number(getOoxmlAttribute(item,'','x')),item]));
      const position=new Map(ordinals.map((index: number,i: number)=>[index,i]));
      const order=[...previous.map(item=>position.get(Number(getOoxmlAttribute(item,'','x')))).filter(i=>i!==undefined),
        ...ordinals.flatMap((old,i)=>old<0?[i]:[])];
      if(order.length!==ordinals.length||new Set(order).size!==order.length)
        throw new Error('切片器与透视缓存的成员不一致。');
      const members=order.map(index=>{
        const item=oldByIndex.get(requirePivot(ordinals[index]))??ooxmlElement(ooxmlName(list.name.prefix,'i',ns));
        setOoxmlAttribute(item,attr('x'),String(index));
        setOoxmlAttribute(item,attr('s'),selection.has(index)?'1':'0');
        return item;
      });
      setOoxmlAttribute(list,attr('count'),String(members.length));
      list.children=[...members,...list.children.filter(item=>item.kind!=='element'||!previous.includes(item))];
    }
    writeXlsxPartTree(entries,control.partPath,document);
  }
}

export function applyXlsxPivotRevisionParts(entries: Map<string, Uint8Array>,revision: PivotRevision) {
  const {profile}=inspectXlsxPackage(entries);
  const {spreadsheetml:ns,relationshipAttributes:relations}=profile;
  const {cache,plans}=revision;
  const attr=(local: string)=>ooxmlName('',local,'');
  if(revision.newCacheId){
    const plan=plans[0];
    writeDefinition(entries,{...plan,destinationPart:plan.table.sourcePart,cacheId:revision.newCacheId},plan.table.partPath);
  }else if(!revision.preserveCache) {
    const first=plans[0];
    const {document:cacheFile,root:cacheRoot}=sourceTree(entries,cache.partPath);
    if(first.sourceRange!==cache.source.reference){
      const source=firstOoxmlElement(cacheRoot,ns,'cacheSource');
      const sheet=source&&firstOoxmlElement(source,ns,'worksheetSource');
      if(!sheet||!first.sourceRange)throw new Error('无法安全更新透视缓存的来源区域');
      setOoxmlAttribute(sheet,attr('ref'),first.sourceRange);
    }
    const cachedFields=firstOoxmlElement(cacheRoot,ns,'cacheFields');
    const generated=parseOoxmlXml(cacheDefinition(first,ns,relations),cache.partPath).children.find(node=>node.kind==='element');
    const newFields=childOoxmlElements(requirePivot(firstOoxmlElement(requirePivot(generated),ns,'cacheFields')),ns,'cacheField');
    const oldFields=childOoxmlElements(requirePivot(cachedFields),ns,'cacheField');
    if(newFields.length!==oldFields.length) throw new Error('Pivot cache field count changed');
    for(const [index,field] of oldFields.entries()){
      const keys=new Set(['sharedItems','fieldGroup']);
      const fresh=childOoxmlElements(requirePivot(newFields[index]),ns).filter(node=>keys.has(node.name.localName));
      field.children=[...nativeChildren(field,fresh),...field.children.filter(node=>
        node.kind!=='element'||node.name.namespaceUri!==ns||!keys.has(node.name.localName))];
    }
    setOoxmlAttribute(cacheRoot,attr('recordCount'),String(first.records.length));
    setOoxmlAttribute(cacheRoot,attr('invalid'),undefined);
    if(revision.controlUpdates)writePivotControlRefresh(entries,revision.controlUpdates);
    writeXlsxPartTree(entries, cache.partPath, cacheFile);
    writeXlsxTemplatePart(entries,requirePivot(cache.records).partPath,cacheRecords(first,ns));

  }

  const editableSections=new Set(['location','pivotFields','rowFields','rowItems','colFields','colItems','pageFields','dataFields']);
  for(const plan of plans){
    const {document,root}=sourceTree(entries,plan.table.partPath);
    if(revision.newCacheId)setOoxmlAttribute(root,attr('cacheId'),String(revision.newCacheId));
    const replacement=requirePivot(parseOoxmlXml(pivotDefinition(plan,ns),plan.table.partPath).children.find(node=>node.kind==='element'));
    const newChildren=childOoxmlElements(replacement,ns).filter(node=>editableSections.has(node.name.localName));
    const originalFields=childOoxmlElements(requirePivot(firstOoxmlElement(root,ns,'pivotFields')),ns,'pivotField');
    const plannedFields=childOoxmlElements(requirePivot(firstOoxmlElement(replacement,ns,'pivotFields')),ns,'pivotField');
    if(originalFields.length!==plannedFields.length) throw new Error('Pivot report field count changed');
    for(const [index,field] of plannedFields.entries()){
      const original=requirePivot(originalFields[index]);
      const sourceField=requirePivot(plan.table.fields[index]);
      if(plan.queryPage&&sourceField.properties?.multipleItemSelectionAllowed&&
          ![plan.queryPage.filter,plan.rowField,plan.columnField,plan.valueField].includes(index)){
        // A dormant filter keeps its item flags, without a page-axis binding.
        field.attributes=original.attributes.filter(attribute=>attribute.name.localName!=='axis');
        field.children=original.children;
        continue;
      }
      if('ignored' in sourceField && sourceField.ignored){
        field.attributes=original.attributes;
        field.children=original.children;
        continue;
      }
      const updates=new Set(plan.writePresentation?['axis','dataField','defaultSubtotal','showAll']:['axis','dataField']);
      if(plan.queryPage)updates.add('multipleItemSelectionAllowed');
      if(plan.table.dataFields[0]?.aggregationType)updates.delete('dataField');
      field.attributes=[...original.attributes.filter(attribute=>!updates.has(attribute.name.localName)),
        ...field.attributes.filter(attribute=>updates.has(attribute.name.localName))];
      field.children.push(...original.children.filter(child=>child.kind!=='element'||child.name.localName!=='items'));
    }
    const firstMeasure=(node: OoxmlXmlElement)=>{
      const fields=firstOoxmlElement(node,ns,'dataFields');
      return fields&&firstOoxmlElement(fields,ns,'dataField');
    };
    const plannedMeasure=firstMeasure(replacement),originalMeasure=firstMeasure(root);
    if(plannedMeasure&&originalMeasure){
      plannedMeasure.attributes.push(...originalMeasure.attributes.filter(attribute=>
        !['name','fld','subtotal','numFmtId'].includes(attribute.name.localName)));
      // A presentation-only edit must retain x14/x15 and opaque extLst payloads.
      plannedMeasure.children.push(...originalMeasure.children);
      if(plan.table.dataFields[0]?.aggregationType){
        // Preserve the legacy fallback. Extended functions are not valid
        // members of the base SpreadsheetML subtotal enumeration.
        for(const key of ['name','fld','subtotal'])
          setOoxmlAttribute(plannedMeasure,attr(key),getOoxmlAttribute(originalMeasure,'',key));
      }
      const numberFormat=getOoxmlAttribute(originalMeasure,'','numFmtId');
      if(numberFormat!==undefined) setOoxmlAttribute(plannedMeasure,attr('numFmtId'),numberFormat);
    }
    const originalLocation=firstOoxmlElement(root,ns,'location');
    const plannedLocation=requirePivot(firstOoxmlElement(replacement,ns,'location'));
    plannedLocation.attributes.push(...requirePivot(originalLocation).attributes.filter(attribute=>
      !['ref','firstHeaderRow','firstDataRow','firstDataCol'].includes(attribute.name.localName)));
    if(plan.queryPage)for(const name of ['rowPageCount','colPageCount'])
      setOoxmlAttribute(plannedLocation,attr(name),plan.queryPage.filter===null?undefined:'1');
    if(!plan.writePresentation&&plan.baseItem!==undefined&&plan.baseItem!==plan.table.dataFields[0]?.baseItem)
      setOoxmlAttribute(requirePivot(plannedMeasure),attr('baseItem'),String(plan.baseItem));
    const settings=plan.writePresentation?plan.presentation:undefined;
    if(settings) {
      const set=(node: OoxmlXmlElement | undefined,key:string,value:string|number|boolean|undefined)=>setOoxmlAttribute(requirePivot(node),attr(key),value==null?undefined:typeof value==='boolean'?String(Number(value)):String(value));
      const row=requirePivot(plannedFields[requirePivot(plan.rowField??undefined)]);
      const setSort=(field: OoxmlXmlElement | undefined,sort: string)=>set(field,'sortType',sort==='manual'?undefined:sort);
      setSort(row,settings.rowSort);
      if(plan.columnField!==null)setSort(plannedFields[plan.columnField],settings.columnSort);
      for(const [key,attrName] of [['rowGrandTotals','rowGrandTotals'],['columnGrandTotals','colGrandTotals'],['showHeaders','showHeaders'],['showDrill','showDrill']] as const){
        if(typeof settings[key]==='boolean')set(root,attrName,settings[key]);
      }
      if(settings.repeatLabels!==undefined)updatePivotLabels(row,ns,settings.repeatLabels);
      if(plan.columnField!==null&&!plan.table.fields[plan.columnField]?.axis){
        const view=plan.table.fieldExtensions?.find(item=>item.role==='pivotTableDefinition');
        const target=requirePivot(plannedFields[plan.columnField]);
        updatePivotLabels(target,ns,view?.fillDownLabelsDefault??false);
        const defaults=plan.table.fieldExtensions?.find(item=>item.role==='pivotTableDefinition16');
        if(defaults){
          set(target,'defaultSubtotal',defaults.EnabledSubtotalsDefault);
          set(target,'subtotalTop',defaults.SubtotalsOnTopDefault);
          set(target,'insertBlankRow',defaults.InsertBlankRowDefault);
        }
      }
      const compact=settings.layout==='compact', outline=settings.layout!=='tabular';
      for (const node of [root,row]) {set(node,'compact',compact);set(node,'outline',outline)}
      set(root,'compactData',compact);
      set(root,'outlineData',outline);
      set(row,'name',settings.caption||undefined);
      for(const key of ['showAll','insertBlankRow','insertPageBreak','subtotalTop'] as const)set(row,key,key==='subtotalTop'?settings.summaryTop:settings[key]);
      set(row,'defaultSubtotal',settings.summary==='auto');
      for (const key of ['sum','countA','avg','max','min','product','count','stdDev','stdDevP','var','varP'])
        set(row,key+'Subtotal',key===settings.summary?true:undefined);
      const needsBase=['difference','percent','percentDiff','runTotal'].includes(settings.showDataAs);
      set(plannedMeasure,'showDataAs',settings.showDataAs);
      set(plannedMeasure,'baseField',needsBase?settings.baseField:undefined);
      set(plannedMeasure,'baseItem',plan.baseItem);
      set(plannedMeasure,'numFmtId',settings.numberFormatId);
      if(settings.filter!==null||plan.table.pageFields.length) {
        set(plannedLocation,'rowPageCount',settings.filter===null?undefined:1);
        set(plannedLocation,'colPageCount',settings.filter===null?undefined:1);
      }
      if(settings.style) {
        let style=firstOoxmlElement(root,ns,'pivotTableStyleInfo');
        if(!style) {
          style=ooxmlElement(ooxmlName(root.name.prefix,'pivotTableStyleInfo',ns));
          const ext=firstOoxmlElement(root,ns,'extLst');
          root.children.splice(ext?root.children.indexOf(ext):root.children.length,0,style);
        }
        for (const [key,xmlKey] of [['name','name'],['showRowHeaders','showRowHeaders'],['showColumnHeaders','showColHeaders'],
          ['showRowStripes','showRowStripes'],['showColumnStripes','showColStripes']] as const)set(style,xmlKey,settings.style[key]);
      }
    }
    const editable=(node: OoxmlXmlNode)=>node.kind==='element'&&node.name.namespaceUri===ns&&editableSections.has(node.name.localName);
    const firstIndex=root.children.findIndex(editable);
    if(firstIndex<0) throw new Error('Pivot report layout is missing');
    root.children=[...root.children.slice(0,firstIndex),...nativeChildren(root,newChildren),
      ...root.children.slice(firstIndex).filter(node=>!editable(node))];
    writeXlsxPartTree(entries, plan.table.partPath, document);
    applyXlsxNativeReportCellWrites(entries,{sheetId:plan.sheetId,writes:plan.writes});
  }
  invalidateXlsxCalculationChain(entries);
}

export function updatePivotLabels(row: OoxmlXmlElement,ns: string,enabled: boolean){
  const x14='http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
  let list=firstOoxmlElement(row,ns,'extLst');
  const found=list&&childOoxmlElements(list,ns,'ext').map(node=>firstOoxmlElement(node,x14,'pivotField')).find(Boolean);
  if(found)setOoxmlAttribute(found,ooxmlName('','fillDownLabels',''),enabled?'1':'0');
  else if(enabled){
    if(!list){list=ooxmlElement(ooxmlName(row.name.prefix,'extLst',ns));row.children.push(list)}
    const ext=parseOoxmlXml('<ext xmlns="'+ns+'" xmlns:x14="'+x14+'" uri="{2946ED86-A175-432a-8AC1-64E0C546D7DE}"><x14:pivotField fillDownLabels="1"/></ext>','pivot-field.xml');
    list.children.push(requirePivot(ext.children.find(n=>n.kind==='element')));
  }
}

// Preserve the report part and cache identity. Only the owning worksheet,
// its relationship and the rectangle change, inside the workbook transaction.
function movePivotToSheet(entries: Map<string, Uint8Array>,ast: SpreadsheetSnapshot,sheet: ToolSheet,table: PivotTable,edit: PivotEdit){
  const target=ast.workbook.sheets.find(s=>s.name===edit.destinationSheet);
  const next=target&&pivotContext(ast).sheets.get(target.id);
  if(!target||!next||next.id===sheet.id||target.state==='hidden'||target.state==='veryHidden'||next.opaqueSource||
    sheet.protection?.sheet||next.protection?.sheet)throw new Error('请选择其他可编辑工作表。');
  if(!table.location?.reference||table.pageFields.length)throw new Error('移动前请先移除报表筛选字段。');
  const move={kind:'sheet.moveRange',sourceSheetId:sheet.id,destinationSheetId:target.id,
    range:table.location.reference,destinationCell:edit.destination};
  const {destination}=xlsxRangeMoveBounds(move);
  const inside=({row,column}: XlsxCellReference)=>row>=destination.start.row&&row<=destination.end.row&&column>=destination.start.column&&column<=destination.end.column;
  const intersects=(reference: string|undefined)=>{
    if(!reference)return false;
    const {start,end}=parseXlsxCellRangeReference(reference);
    return start.row<=destination.end.row&&end.row>=destination.start.row&&start.column<=destination.end.column&&end.column>=destination.start.column;
  };
  const data=requirePivot(pivotContext(ast).catalog);
  if(next.cells.some(c=>inside(c)&&(c.content||c.formula||c.formulaMembership||c.metadata))||
     [...(next.comments??[]),...(next.reviewConversations??[]),...(next.hyperlinks??[])].some(c=>intersects(c.reference))||
     next.sparklines?.some(c=>intersects(c.targetCell))||next.tables?.some(t=>intersects(t.range))||
     data.pivotTables.some(t=>t.sourcePart===next.partPath&&intersects(t.location?.reference))||
     data.pivotCacheDefinitions.some(c=>c.source.sheetName===target.name&&intersects(c.source.reference)))
    throw new Error('透视表目标已有数据或与其他结构重叠。');
  applyXlsxRangeMove(entries,move);
  const links=readXlsxPackageGraph(entries).relationshipSets;
  const parent=links.find(set=>set.sourcePart===sheet.partPath)?.relationships.find(r=>r.id===table.relationshipId);
  if(!parent?.type.endsWith('/pivotTable'))throw new Error('缺少原透视表连接。');
  const used=new Set(links.find(set=>set.sourcePart===next.partPath)?.relationships.map(r=>r.id));
  let index=1;
  while(used.has('rId'+index))index++;
  const drafts=xlsxPartDrafts(entries);
  updateOoxmlRelationships(entries,sheet.partPath,{removeIds:[parent.id]},drafts);
  updateOoxmlRelationships(entries,next.partPath,{upsert:[{id:'rId'+index,type:parent.type,
    target:path.relative(path.dirname(next.partPath),table.partPath),targetMode:'Internal'}]},drafts);
  invalidateXlsxCalculationChain(entries);
  return formatXlsxCellReference(destination.start)+':'+formatXlsxCellReference(destination.end);
}

export function applyXlsxPivotOptions(entries: Map<string, Uint8Array>,ast: SpreadsheetSnapshot,edit: PivotEdit){
  const {catalog,sheets}=pivotContext(ast);
  if(edit.sheetId===undefined)throw new Error('无法编辑当前透视表。');
  const sheet=sheets.get(edit.sheetId);
  const table=catalog?.pivotTables.find(t=>t.id===edit.pivotId&&t.sourcePart===sheet?.partPath);
  if(!catalog||!sheet||sheet.opaqueSource||!table||pivotLocked(sheet.protection))throw new Error('无法编辑当前透视表');
  if(reportBlocked(table))throw new Error('透视表要求未支持的更新功能。');
  const {document,root}=sourceTree(entries,table.partPath);
  const ns=root.name.namespaceUri;
  const set=(node: OoxmlXmlElement | undefined,k: string,v: string | boolean | undefined)=>setOoxmlAttribute(requirePivot(node),ooxmlName('',k,''),typeof v==='boolean'?String(Number(v)):v);
  const links=catalog.pivotLinks;
  const equal=(name: string)=>name?.toLowerCase()===table.name.toLowerCase();
  const linked=[...links?.slicers??[],...links?.timelines??[]].some(link=>link.references.some(r=>equal(r.name)))||
    links?.charts?.some(c=>equal(c.name));
  if(edit.destinationSheet!==undefined){
    if(linked||edit.remove||edit.clear)throw new Error('请先解除图表和控件的报表连接。');
    const location=firstOoxmlElement(root,ns,'location');
    set(location,'ref',movePivotToSheet(entries,ast,sheet,table,edit));
  }
  if(edit.remove||edit.clear){
    if(!edit.remove&&table.subtotalExtensions?.some(item=>item.binding==='unresolved-line'))
      throw new Error('无法确认扩展小计的行列位置，不能清空透视表。');
    if(linked)throw new Error('请先取消与此报表连接的图表、切片器或时间线。');
    const {start,end}=parseXlsxCellRangeReference(requirePivot(table.location).reference);
    if((end.row-start.row+1)*(end.column-start.column+1)>100000)throw new RangeError('报表过大');
    const writes:ReportCell[]=[];
    for(let row=start.row;row<=end.row;row++)for(let column=start.column;column<=end.column;column++)
      writes.push({cell:formatXlsxCellReference({row,column}),content:{kind:'blank'}});
    if(table.pageFields.length&&start.row>1)for(const column of [start.column,start.column+1])
      writes.push({cell:formatXlsxCellReference({row:start.row-1,column}),content:{kind:'blank'}});
    assertPivotWrites(ast,sheet,writes);
    applyXlsxNativeReportCellWrites(entries,{sheetId:edit.sheetId,writes});
    invalidateXlsxCalculationChain(entries);
    if(edit.remove){
      updateOoxmlRelationships(entries,sheet.partPath,{removeIds:[table.relationshipId]},xlsxPartDrafts(entries));
      entries.delete(table.partPath);
      entries.delete(path.join(path.dirname(table.partPath),'_rels',path.basename(table.partPath)+'.rels'));
      updateOoxmlContentTypes(entries,{overrides:{[table.partPath]:null}},xlsxPartDrafts(entries));
      return;
    }
    const drop=new Set(['rowFields','rowItems','colFields','colItems','pageFields','dataFields','filters','formats','conditionalFormats']);
    root.children=root.children.filter(c=>c.kind!=='element'||!drop.has(c.name.localName));
    const fields=firstOoxmlElement(root,ns,'pivotFields');
    for(const field of childOoxmlElements(requirePivot(fields),ns,'pivotField')){
      field.attributes=[];field.children=[];
    }
    const location=firstOoxmlElement(root,ns,'location');
    for(const k of ['firstHeaderRow','firstDataRow','firstDataCol'])set(location,k,'0');
    for(const k of ['rowPageCount','colPageCount'])set(location,k,undefined);
  }
  setPivotViewOptions(root,edit);
  if(edit.name!==undefined){
    const name=String(edit.name).trim();
    if(!name||name.length>255||/[\x00-\x1f]/u.test(name)||catalog.pivotTables.some(t=>t.id!==table.id&&t.name.toLowerCase()===name.toLowerCase()))
      throw new Error('透视表名称不可为空或重复。');
    if(linked&&name!==table.name)throw new Error('请先解除图表和控件的报表连接。');
    set(root,'name',name);
  }
  for(const k of ['showDrill','showHeaders','showDataTips','preserveFormatting','enableDrill'] as const)
    if(typeof edit[k]==='boolean')set(root,k,edit[k]);
  writeXlsxPartTree(entries,table.partPath,document);
}

// Work on the two native part trees inside one source transaction. The caller
// publishes the new workbook only after the cell writes and both trees validate.
export function applyXlsxPivotCalculation(entries: Map<string, Uint8Array>,ast: SpreadsheetSnapshot,edit: PivotEdit){
  const {catalog,sheets}=pivotContext(ast);
  if(edit.sheetId===undefined)throw new Error('无法编辑当前透视表。');
  const sheet=sheets.get(edit.sheetId);
  const table=catalog?.pivotTables.find(t=>t.id===edit.pivotId&&t.sourcePart===sheet?.partPath);
  if(!catalog||!sheet||!table||pivotLocked(sheet.protection)||sheet.opaqueSource)throw new Error('无法编辑当前透视表。');
  const cache=catalog.pivotCacheDefinitions.find(c=>c.cacheId===table.cacheId&&(!table.cachePartPath||table.cachePartPath===c.partPath));
  if(unsupportedRefresh(table)||cache&&cacheBlocked(cache))throw new Error('无法重建带有版本或筛选设置的透视表。');
  if(table.subtotalExtensions?.some(item=>item.binding!=='reference'&&item.subtotals.length))
    throw new Error('请保留扩展小计的成员位置，不能重建字段。');
  const state=pivotCalculations(catalog,table,cache);
  if(!state.available||!cache?.records||!table.location)throw new Error(state.reason);
  const {mode,order}=edit;
  const name=typeof edit.name==='string'?edit.name.trim():'';
  const formula=typeof edit.formula==='string'?edit.formula.trim().replace(/^=/u,'').trim():'';
  if(mode!=='order'&&(mode!=='field'&&mode!=='item'||!name||name.length>255||!formula||/[\u0000-\u001f]/u.test(name+formula)))
    throw new Error('请填写有效的计算名称和公式。');
  const row=requirePivot(table.rowAxis.fields[0]),column=table.columnAxis.fields[0],measure=requirePivot(table.dataFields[0]);
  const {start,end}=parseXlsxCellRangeReference(requirePivot(table.location).reference);
  const top=start.row+table.location.firstDataRow,left=start.column+table.location.firstDataColumn;
  // A missing cache value is an ordinary group. Keep it distinct from the
  // grand-total marker and from user text such as "(blank)" or "null".
  const empty=Symbol('blank pivot member');
  type Member=string|typeof empty;
  const memberName=(value:PivotCache['fields'][number]['sharedItems'][number]|undefined):Member=>value===null?empty:String(value);
  const members=(axis:PivotTable['rowAxis'],field:number)=>axis.items.map((entry):Member|null=>{
    if(entry.kind==='grand')return null;
    const idx=table.fields[field]?.items[requirePivot(entry.indexes[0])]?.cacheIndex;
    const value=idx===undefined?undefined:cache.fields[field]?.sharedItems[idx];
    if(entry.kind!=='data'||value===undefined||value!==null&&typeof value==='object')throw new Error('不能覆盖包含小计或错误的报表。');
    return memberName(value);
  });
  const rows=members(table.rowAxis,row),cols=column===undefined?[null]:members(table.columnAxis,column);
  if(left!==start.column+1||rows.length!==end.row-top+1||cols.length!==end.column-left+1||
     rows.length*cols.length>100000||new Set(rows).size!==rows.length||new Set(cols).size!==cols.length||
     (rows.includes(null)&&rows.at(-1)!==null))throw new Error('当前透视表的行列布局不适用。');
  const fields:Calculation[]=state.fields.map(f=>({...f,formula:requirePivot(f.formula)}));
  const items:Calculation[]=state.items.map(item=>({index:item.index,name:String(item.name),formula:requirePivot(item.formula)}));
  const names=cache.fields.map(f=>f.name);
  const fieldNames=cache.fields.filter(f=>f.databaseField&&!f.formula).map(f=>f.name);
  const itemNames=rows.filter((n):n is Member=>n!==null&&!items.some(i=>i.name===n));
  const definitions:Calculation[]=mode==='field'?fields:items;
  const old=definitions.find(f=>f.name===name);
  const added=mode!=='order'&&!old;
  if(mode==='order'){
    if(!isList(order)||!order.length||order.length!==items.length||new Set(order).size!==items.length||
      !order.every(i=>Number.isInteger(i)&&i>=0&&i<items.length))throw new Error('求解次序不完整。');
    items.splice(0,items.length,...order.map(i=>requirePivot(items[i])));
  }else if(old){
    old.formula=formula;
  }else{
    const taken=mode==='field'?names:requirePivot(cache.fields[row]).sharedItems;
    if(taken.some(n=>String(n).toLowerCase()===name.toLowerCase()))throw new Error('该名称已被使用。');
    definitions.push({name,formula,index:mode==='field'?names.length:items.length});
    if(mode==='item')rows.splice(rows.at(-1)===null?rows.length-1:rows.length,0,name);
  }
  if(fields.length+items.length>128)throw new Error('计算字段和计算项过多。');
  const compile=(list:Calculation[],available:string[],axis?:string)=>list.map(entry=>{
    const program=compilePivotExpression(entry.formula,available,axis);
    available.push(entry.name);
    return {...entry,program};
  });
  const measures=compile(fields,fieldNames),calculated=compile(items,itemNames.filter((item):item is string=>item!==empty),names[row]);
  const measureName=mode==='field'?name:requirePivot(names[measure.field]);
  const operands=new Set([measureName,...measures.flatMap(m=>[...m.program.refs])]);
  const indexes=cache.fields.filter(f=>f.databaseField&&operands.has(f.name));
  const buckets=new Map<string,Map<string,number>>(),key=(r:Member,c:Member|null)=>JSON.stringify([r===empty,r,c===empty,c]);
  const rowSet=new Set(itemNames),colSet=new Set(cols);
  if(cache.records.rows.length*Math.max(1,indexes.length)>3000000||
     rows.length*cols.length*(fields.length+items.length)>1000000)throw new Error('透视公式计算规模过大。');
  for(const record of cache.records.rows){
    const r=memberName(record[row]),c=column===undefined?null:memberName(record[column]);
    if(!rowSet.has(r)||!colSet.has(c))throw new Error('报表与缓存成员不一致，请先刷新。');
    const groups:(Member|null)[]=c!==null&&colSet.has(null)?[c,null]:[c];
    for(const x of groups){
      const id=key(r,x),values=buckets.get(id)??new Map<string,number>();
      for(const f of indexes){
        const v=record[f.index];
        if(typeof v==='number')values.set(f.name,(values.get(f.name)??0)+v);
        else if(v&&typeof v==='object')throw new Error('源字段有错误值。');
      }
      buckets.set(id,values);
    }
  }
  const writes:ReportCell[]=[],ref=(row: number,column: number)=>formatXlsxCellReference({row,column});
  const label=(r: number,c: number,text: string)=>writes.push({cell:ref(r,c),content:{kind:'inlineString',value:{kind:'plain',text}}});
  if(mode==='field')label(start.row,column===undefined?left:start.column,name);
  if(mode==='item'&&added){
    if(end.row>=1048576)throw new Error('工作表没有足够的行。');
    const structures:Parameters<typeof pivotStructureReference>[0][]=[...sheet.mergedRanges??[],...sheet.tables??[],...catalog.pivotTables.filter(t=>t.sourcePart===sheet.partPath&&t.id!==table.id)];
    if(cache.source.sheetName===sheet.name)structures.push(cache.source);
    if(sheet.cells.some(c=>c.row===end.row+1&&c.column>=start.column&&c.column<=end.column&&(c.content||c.formula||c.formulaMembership||c.metadata))||
       structures.some(t=>{
         const address=pivotStructureReference(t);
         if(!address)return false;
         const b=parseXlsxCellRangeReference(address);
         return b.start.row<=end.row+1&&b.end.row>end.row&&b.end.column>=start.column&&b.start.column<=end.column;
       }))throw new Error('新增计算项将覆盖已有内容或工作表结构。');
    label(top+rows.indexOf(name),start.column,name);
    if(rows.at(-1)===null)label(end.row+1,start.column,table.grandTotalCaption??'Grand Total');
  }
  cols.forEach((c,j)=>{
    const results=new Map<string,number>(),all=new Map<string,number>();
    let blankResult:number|undefined;
    const evaluate=(values: Map<string,number>)=>{
      for(const field of measures)values.set(field.name,field.program.evaluate(values));
      return values.get(measureName)??0;
    };
    for(const r of itemNames){
      const values=buckets.get(key(r,c));
      if(!values)continue;
      for(const [k,v] of values)all.set(k,(all.get(k)??0)+v);
      if(r===empty)blankResult=evaluate(values);
      else results.set(r,evaluate(values));
    }
    let total=evaluate(all);
    for(const item of calculated){
      const value=item.program.evaluate(results);
      results.set(item.name,value);
      total+=value;
    }
    rows.forEach((r,i)=>{
      const value=r===null?total:r===empty?blankResult:results.get(r);
      writes.push({cell:ref(top+i,left+j),content:value===undefined?{kind:'blank'}:{kind:'number',value}});
    });
  });
  writeCalculations(entries,table,cache,{mode,added,...optionalField('order', order),name,
    formula:mode==='item'?requirePivot(calculated.find(f=>f.name===name)).program.formula:formula,...optionalField('old', old),row,reference:ref(start.row,start.column)+':'+ref(end.row+1,end.column)});
  assertPivotWrites(ast,sheet,writes);
  applyXlsxNativeReportCellWrites(entries,{sheetId:edit.sheetId,writes});
  invalidateXlsxCalculationChain(entries);
}

function writeCalculations(entries: Map<string, Uint8Array>,table:PivotTable,cache:PivotCache,{mode,added,order,name,formula,old,row,reference}:CalculationEdit){
  const t=sourceTree(entries,table.partPath),c=sourceTree(entries,cache.partPath);
  const ns=t.root.name.namespaceUri;
  const child=(node: OoxmlXmlElement | undefined,key: string)=>node&&firstOoxmlElement(node,ns,key);
  const list=(node: OoxmlXmlElement | undefined,key: string)=>childOoxmlElements(requirePivot(node),ns,key);
  const set=(node: OoxmlXmlElement | undefined,key: string,value:number|string)=>setOoxmlAttribute(requirePivot(node),ooxmlName('',key,''),String(value));
  const make=(parent: OoxmlXmlElement,key: string,attrs: Record<string,string|number>={},children: OoxmlXmlElement[]=[])=>ooxmlElement(ooxmlName(parent.name.prefix,key,ns),
    Object.entries(attrs).map(([name,v])=>({name:ooxmlName('',name,''),value:String(v)})),children);
  const add=(parent: OoxmlXmlElement | undefined,node: OoxmlXmlElement,before?: OoxmlXmlElement)=>{
    const holder=requirePivot(parent);
    holder.children.splice(before?holder.children.indexOf(before):holder.children.length,0,node);
    set(holder,'count',childOoxmlElements(holder).length);
  };
  const cacheFields=child(c.root,'cacheFields'),pivotFields=child(t.root,'pivotFields');
  const calculated=child(c.root,'calculatedItems');
  if(mode==='order'){
    if(!calculated||!order)throw new Error('求解次序不完整。');
    const nodes=list(calculated,'calculatedItem');
    let position=0;
    calculated.children=calculated.children.map(n=>n.kind==='element'&&nodes.includes(n)?requirePivot(nodes[requirePivot(order[position++])]):n);
  }else if(mode==='field'){
    const index=old?.index??cache.fields.length;
    if(added){
      add(cacheFields,make(c.root,'cacheField',{name,databaseField:0,formula}));
      add(pivotFields,make(t.root,'pivotField',{showAll:0,dataField:1}));
    }else set(list(cacheFields,'cacheField')[index],'formula',formula);
    const p=list(pivotFields,'pivotField');
    set(p[requirePivot(table.dataFields[0]).field],'dataField',0);
    set(p[index],'dataField',1);
    const data=child(child(t.root,'dataFields'),'dataField');
    set(data,'fld',index);
    set(data,'name',name);
  }else if(!added){
    set(list(calculated,'calculatedItem')[requirePivot(old).index],'formula',formula);
  }else{
    const shared=child(list(cacheFields,'cacheField')[row],'sharedItems');
    const index=requirePivot(cache.fields[row]).sharedItems.length;
    add(shared,make(c.root,'s',{v:name,f:1}));
    set(shared,'containsString',1);
    set(shared,'containsSemiMixedTypes',1);
    const items=child(list(pivotFields,'pivotField')[row],'items');
    const tail=list(items,'item').find(node=>getOoxmlAttribute(node,'','t')==='default');
    const position=tail?list(items,'item').indexOf(tail):list(items,'item').length;
    add(items,make(t.root,'item',{x:index,f:1}),tail);
    const axis=child(t.root,'rowItems');
    add(axis,make(t.root,'i',{},[make(t.root,'x',{v:position})]),
      list(axis,'i').find(i=>getOoxmlAttribute(i,'','t')==='grand'));
    set(child(t.root,'location'),'ref',reference);
    const container=calculated??make(c.root,'calculatedItems');
    if(!calculated){
      const next=childOoxmlElements(c.root).find(n=>['calculatedMembers','dimensions','measureGroups','maps','extLst'].includes(n.name.localName));
      c.root.children.splice(next?c.root.children.indexOf(next):c.root.children.length,0,container);
    }
    const item=make(c.root,'reference',{field:row,count:1},[make(c.root,'x',{v:index})]);
    const refs=make(c.root,'references',{count:1},[item]);
    const area=make(c.root,'pivotArea',{axis:'axisRow',field:row},[refs]);
    add(container,make(c.root,'calculatedItem',{field:row,formula},[area]));
  }
  writeXlsxPartTree(entries,cache.partPath,c.document);
  writeXlsxPartTree(entries,table.partPath,t.document);
}
