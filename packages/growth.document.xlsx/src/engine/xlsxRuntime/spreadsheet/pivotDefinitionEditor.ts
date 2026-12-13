// @ts-nocheck
import { readXlsxPackageGraph, readXlsxPartTree, writeXlsxPartTree, writeXlsxTemplatePart, xlsxPartDrafts } from '../opc/partTrees.js';
import { posix as path } from 'node:path';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName, parseOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { applyXlsxNativeReportCellWrites } from './analysisReportEditor.js';
import { invalidateXlsxCalculationChain } from './calculationChain.js';
import { inspectXlsxPackage } from './package.js';

const content='application/vnd.openxmlformats-officedocument.spreadsheetml.';
const xmlns='http://www.w3.org/2000/xmlns/';
const xml=value=>String(value).replace(/[&<>"'\t\r\n]/gu,character=>({
  '&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&apos;','\t':'&#9;','\r':'&#13;','\n':'&#10;',
})[character]);
const decl='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const itemKey=item=>JSON.stringify([item.kind,item.value ?? item.code ?? null]);

export function xlsxPivotPartPaths(workbookPart,cacheId) {
  const folder=path.dirname(workbookPart);
  return {
    tablePart:path.join(folder,'pivotTables','mokrewPivot'+cacheId+'.xml'),
    cachePart:path.join(folder,'pivotCache','mokrewCache'+cacheId+'.xml'),
    recordsPart:path.join(folder,'pivotCache','mokrewRecords'+cacheId+'.xml'),
  };
}

export function applyXlsxPivotDefinition(entries,edit) {
  const {profile,parts}=inspectXlsxPackage(entries);
  const workbookPart=parts.workbook;
  const {tablePart,cachePart,recordsPart}=xlsxPivotPartPaths(workbookPart,edit.cacheId);
  if([tablePart,cachePart,recordsPart].some(part=>entries.has(part))) throw new Error('A pivot package part already uses this identifier');
  const {spreadsheetml:ns, relationshipAttributes:relations,documentRelationships:relationTypes}=profile;
  const model=readXlsxPackageGraph(entries);
  const idFor=part=>{
    const taken=new Set(model.relationshipSets.find(set=>set.sourcePart===part)?.relationships.map(item=>item.id));
    let index=1;
    while(taken.has('rId'+index)) index+=1;
    return 'rId'+index;
  };
  const addRelation=(from,to,type,id)=>updateOoxmlRelationships(entries,from,{
    upsert:[{id,type:relationTypes+'/'+type,target:path.relative(path.dirname(from),to),targetMode:'Internal'}],
  }, xlsxPartDrafts(entries));
  const workbookLink=idFor(workbookPart);
  writeXlsxTemplatePart(entries,cachePart,cacheDefinition(edit,ns,relations));
  writeXlsxTemplatePart(entries,recordsPart,cacheRecords(edit,ns));
  writeXlsxTemplatePart(entries,tablePart,pivotDefinition(edit,ns));
  addRelation(workbookPart,cachePart,'pivotCacheDefinition',workbookLink);
  addRelation(edit.destinationPart,tablePart,'pivotTable',idFor(edit.destinationPart));
  addRelation(cachePart,recordsPart,'pivotCacheRecords','rId1');
  addRelation(tablePart,cachePart,'pivotCacheDefinition','rId1');
  updateOoxmlContentTypes(entries,{overrides:{
    [cachePart]:content+'pivotCacheDefinition+xml',[recordsPart]:content+'pivotCacheRecords+xml',[tablePart]:content+'pivotTable+xml',
  }}, xlsxPartDrafts(entries));
  const document=readXlsxPartTree(entries, workbookPart);
  const root=document.children.find(node=>node.kind==='element');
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

function pivotValue(value) {
  if(value.kind==='blank') return '<m/>';
  const kind={text:'s',number:'n',boolean:'b',error:'e',date:'d'}[value.kind];
  if(!kind) throw new Error('Unsupported cell value in the pivot cache');
  const raw=value.kind==='error' ? value.code : value.kind==='boolean' ? Number(value.value) : value.value;
  return '<'+kind+' v="'+xml(raw)+'"/>';
}
function sharedItems(values) {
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
function cacheDefinition(edit,ns,relations) {
  return decl+'<pivotCacheDefinition xmlns="'+ns+'" xmlns:r="'+relations+'" r:id="rId1" recordCount="'+edit.records.length+
    '" createdVersion="3" refreshedVersion="3" minRefreshableVersion="3" saveData="1">'+
    '<cacheSource type="worksheet"><worksheetSource sheet="'+xml(edit.sourceSheet)+'" ref="'+xml(edit.sourceRange)+'"/></cacheSource>'+
    '<cacheFields count="'+edit.headers.length+'">'+edit.headers.map((name,index)=>'<cacheField name="'+xml(name)+'" numFmtId="0">'+
      sharedItems(edit.shared[index])+dateGroup(edit.grouping,index)+'</cacheField>').join('')+'</cacheFields></pivotCacheDefinition>';
}
function dateGroup(group,index) {
  if(group?.field!==index) return '';
  return '<fieldGroup base="'+index+'"><rangePr groupBy="'+group.unit+'" startDate="'+xml(group.start)+'" endDate="'+xml(group.end)+'"/>'+
    '<groupItems count="'+group.labels.length+'">'+group.labels.map(value=>pivotValue({kind:'text',value})).join('')+'</groupItems></fieldGroup>';
}
function cacheRecords(edit,ns) {
  const indices=edit.shared.map(items=>new Map(items.map((item,index)=>[itemKey(item),index])));
  return decl+'<pivotCacheRecords xmlns="'+ns+'" count="'+edit.records.length+'">'+edit.records.map(row=>'<r>'+row.map((value,index)=>
    indices[index].size ? '<x v="'+indices[index].get(itemKey(value))+'"/>' : pivotValue(value)).join('')+'</r>').join('')+'</pivotCacheRecords>';
}
function axisCacheIndexes(edit,index) {
  return edit.axisCacheIndexes?.[index]??edit.shared[index].map((_,item)=>item);
}
function axisItems(edit,index,prefix) {
  if(index===null) return '';
  const items=axisCacheIndexes(edit,index);
  const space=prefix==='row' && edit.presentation?.insertBlankRow;
  const lines=items.flatMap((_,item)=>[
    ...(space && item ? ['<i t="blank"><x/></i>'] : []),
    '<i><x'+(item ? ' v="'+item+'"' : '')+'/></i>',
  ]);
  return '<'+prefix+'Fields count="1"><field x="'+index+'"/></'+prefix+'Fields><'+prefix+'Items count="'+(lines.length+1)+'">'+
    lines.join('')+'<i t="grand"><x/></i></'+prefix+'Items>';
}
function pivotDefinition(edit,ns) {
  const fields=edit.headers.map((_,index)=>{
    const axis=index===edit.rowField?'axisRow':index===edit.columnField?'axisCol':index===edit.presentation?.filter?'axisPage':'';
    const atoms=axis ? ' axis="'+axis+'" defaultSubtotal="0"' : (index===edit.valueField ? ' dataField="1"' : '');
    const members=axis?[...axisCacheIndexes(edit,index),...(edit.unusedAxisMembers?.[index]??[])]:[];
    const hidden=edit.hiddenAxisMembers?.[index]??[];
    const items=axis ? '<items count="'+(members.length+hidden.length)+'">'+members.map(item=>'<item x="'+item+'"/>').join('')+
      hidden.map(item=>'<item x="'+item+'" h="1"/>').join('')+'</items>' : '';
    return '<pivotField compact="0" showAll="0"'+atoms+'>'+items+'</pivotField>';
  }).join('');
  const twoAxes=edit.columnField!==null;
  const defaultColumns=twoAxes ? '' : '<colItems count="1"><i t="data"><x/></i></colItems>';
  return decl+'<pivotTableDefinition xmlns="'+ns+'" name="'+xml(edit.name)+'" cacheId="'+edit.cacheId+'" dataCaption="'+xml(edit.dataCaption)+
    '" grandTotalCaption="Grand Total" showDrill="1" compact="0" compactData="0" outline="0" outlineData="0" rowGrandTotals="1" colGrandTotals="1" createdVersion="3" updatedVersion="3">'+
    '<location ref="'+xml(edit.location)+'" firstHeaderRow="'+Number(twoAxes)+'" firstDataRow="'+(twoAxes?2:1)+'" firstDataCol="1"/>'+
    '<pivotFields count="'+edit.headers.length+'">'+fields+'</pivotFields>'+
    axisItems(edit,edit.rowField,'row')+axisItems(edit,edit.columnField,'col')+defaultColumns+
    (edit.presentation?.filter!=null?'<pageFields count="1"><pageField fld="'+edit.presentation.filter+'" hier="-1"'+
      (edit.presentation.selected!=null?' item="'+edit.presentation.selected+'"':'')+'/></pageFields>':'')+
    '<dataFields count="1"><dataField name="'+xml(edit.fieldCaption)+'" fld="'+edit.valueField+'" subtotal="'+edit.subtotal+'" numFmtId="0"/></dataFields>'+
    '<pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" showLastColumn="1"/></pivotTableDefinition>';
}

function sourceTree(entries,part) {
  const document=readXlsxPartTree(entries, part);
  const root=document.children.find(node=>node.kind==='element');
  if(!root) throw new Error('Missing XLSX pivot part '+part);
  return {document,root};
}

function nativeChildren(parent,children) {
  const ns=parent.name.namespaceUri;
  function rebase(node) {
    if(node.kind!=='element') return node;
    return {...node,name:node.name.namespaceUri===ns?ooxmlName(parent.name.prefix,node.name.localName,ns):node.name,
      children:node.children.map(rebase)};
  }
  return children.map(rebase);
}

export function applyXlsxPivotRevisionParts(entries,revision) {
  const {profile}=inspectXlsxPackage(entries);
  const {spreadsheetml:ns,relationshipAttributes:relations}=profile;
  const {cache,plans}=revision;
  const attr=local=>ooxmlName('',local,'');
  if(!revision.preserveCache) {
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
    const newFields=childOoxmlElements(firstOoxmlElement(generated,ns,'cacheFields'),ns,'cacheField');
    const oldFields=childOoxmlElements(cachedFields,ns,'cacheField');
    if(newFields.length!==oldFields.length) throw new Error('Pivot cache field count changed');
    for(const [index,field] of oldFields.entries()){
      const keys=new Set(['sharedItems','fieldGroup']);
      const fresh=childOoxmlElements(newFields[index],ns).filter(node=>keys.has(node.name.localName));
      field.children=[...nativeChildren(field,fresh),...field.children.filter(node=>
        node.kind!=='element'||node.name.namespaceUri!==ns||!keys.has(node.name.localName))];
    }
    setOoxmlAttribute(cacheRoot,attr('recordCount'),String(first.records.length));
    writeXlsxPartTree(entries, cache.partPath, cacheFile);
    writeXlsxTemplatePart(entries,cache.records.partPath,cacheRecords(first,ns));

  }

  const editableSections=new Set(['location','pivotFields','rowFields','rowItems','colFields','colItems','pageFields','dataFields']);
  for(const plan of plans){
    const {document,root}=sourceTree(entries,plan.table.partPath);
    const replacement=parseOoxmlXml(pivotDefinition(plan,ns),plan.table.partPath).children.find(node=>node.kind==='element');
    const newChildren=childOoxmlElements(replacement,ns).filter(node=>editableSections.has(node.name.localName));
    const originalFields=childOoxmlElements(firstOoxmlElement(root,ns,'pivotFields'),ns,'pivotField');
    const plannedFields=childOoxmlElements(firstOoxmlElement(replacement,ns,'pivotFields'),ns,'pivotField');
    if(originalFields.length!==plannedFields.length) throw new Error('Pivot report field count changed');
    for(const [index,field] of plannedFields.entries()){
      const original=originalFields[index];
      const updates=new Set(plan.writePresentation?['axis','dataField','defaultSubtotal','showAll']:['axis','dataField']);
      field.attributes=[...original.attributes.filter(attribute=>!updates.has(attribute.name.localName)),
        ...field.attributes.filter(attribute=>updates.has(attribute.name.localName))];
      field.children.push(...original.children.filter(child=>child.kind!=='element'||child.name.localName!=='items'));
    }
    const plannedMeasure=firstOoxmlElement(firstOoxmlElement(replacement,ns,'dataFields'),ns,'dataField');
    const originalMeasure=firstOoxmlElement(firstOoxmlElement(root,ns,'dataFields'),ns,'dataField');
    plannedMeasure.attributes.push(...originalMeasure.attributes.filter(attribute=>
      !['name','fld','subtotal','numFmtId'].includes(attribute.name.localName)));
    const numberFormat=getOoxmlAttribute(originalMeasure,'','numFmtId');
    if(numberFormat!==undefined) setOoxmlAttribute(plannedMeasure,attr('numFmtId'),numberFormat);
    const originalLocation=firstOoxmlElement(root,ns,'location');
    const plannedLocation=firstOoxmlElement(replacement,ns,'location');
    plannedLocation.attributes.push(...originalLocation.attributes.filter(attribute=>
      !['ref','firstHeaderRow','firstDataRow','firstDataCol'].includes(attribute.name.localName)));
    const settings=plan.writePresentation?plan.presentation:undefined;
    if(settings) {
      const set=(node,key,value)=>setOoxmlAttribute(node,attr(key),value==null?undefined:typeof value==='boolean'?String(Number(value)):String(value));
      const row=plannedFields[plan.rowField];
      const compact=settings.layout==='compact', outline=settings.layout!=='tabular';
      for (const node of [root,row]) {set(node,'compact',compact);set(node,'outline',outline)}
      set(root,'compactData',compact);
      set(root,'outlineData',outline);
      set(row,'name',settings.caption||undefined);
      for(const key of ['showAll','insertBlankRow','insertPageBreak','subtotalTop'])set(row,key,key==='subtotalTop'?settings.summaryTop:settings[key]);
      set(row,'defaultSubtotal',settings.summary==='auto');
      for (const key of ['sum','countA','avg','max','min','product','count','stdDev','stdDevP','var','varP'])
        set(row,key+'Subtotal',key===settings.summary?true:undefined);
      const needsBase=['difference','percent','percentDiff','runTotal'].includes(settings.showDataAs);
      set(plannedMeasure,'showDataAs',settings.showDataAs);
      set(plannedMeasure,'baseField',needsBase?settings.baseField:undefined);
      set(plannedMeasure,'baseItem',needsBase&&settings.showDataAs!=='runTotal'?settings.baseItem:undefined);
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
          ['showRowStripes','showRowStripes'],['showColumnStripes','showColStripes']])set(style,xmlKey,settings.style[key]);
      }
    }
    const editable=node=>node.kind==='element'&&node.name.namespaceUri===ns&&editableSections.has(node.name.localName);
    const firstIndex=root.children.findIndex(editable);
    if(firstIndex<0) throw new Error('Pivot report layout is missing');
    root.children=[...root.children.slice(0,firstIndex),...nativeChildren(root,newChildren),
      ...root.children.slice(firstIndex).filter(node=>!editable(node))];
    writeXlsxPartTree(entries, plan.table.partPath, document);
    applyXlsxNativeReportCellWrites(entries,{sheetId:plan.sheetId,writes:plan.writes});
  }
  invalidateXlsxCalculationChain(entries);
}
