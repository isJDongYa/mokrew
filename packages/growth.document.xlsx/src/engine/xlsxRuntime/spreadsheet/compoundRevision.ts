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
import { omitUndefined, optionalField, isObject } from '@mokrew/contracts/field-values';
import type { OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { xlsxInlineText } from './richText.js';

import { xlsxIsoDateSerial, type XlsxDateSystem } from './dateSerial.js';
import { validPropertyDate } from '@mokrew/document/opc/ooxml/properties';
import { readXlsxPackageGraph, readXlsxPartTree, writeXlsxPartTree, xlsxPartDrafts } from '../opc/partTrees.js';
import { posix as path } from 'node:path';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { firstOoxmlElement,getOoxmlAttribute,ooxmlName,setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { inspectXlsxPackage } from './package.js';
import type { XlsxWorkbookRevisionHistory } from './revisionHistory.js';

type Stamp={ guid:string; dateTime:string; author:string };
type Cell={ reference:string; styleIndex?:number; content?: import('./calculationTypes.js').CellContent; formula?:{text?:string} };
type Sheet={id:string;sheetId:number};
type Workbook={workbook:{properties:{dateSystem:XlsxDateSystem};conformance?:string;revisionHistory?:XlsxWorkbookRevisionHistory;sheets:readonly Sheet[]};
  worksheets:ReadonlyMap<string,{cells:readonly Cell[]}>; sharedStrings:readonly {text?:string}[] };
type CellState={ type:string; value?:string; formula?:string; style?:number };
const key=(name:string)=>ooxmlName('',name,'');
const reviewLogContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.revisionLog+xml';

function isStamp(value:unknown):value is Stamp {
  if (!isObject(value)) return false;
  const stamp=value;
  return typeof stamp.guid==='string' && /^\{[a-f\d]{8}-[a-f\d]{4}-[a-f\d]{4}-[a-f\d]{4}-[a-f\d]{12}\}$/iu.test(stamp.guid)
    && typeof stamp.dateTime==='string' && validPropertyDate(stamp.dateTime,'filetime')
    && typeof stamp.author==='string' && stamp.author.trim().length>0 && stamp.author.length<=54;
}
function cellState(cell:Cell | undefined,book:Workbook):CellState {
  const strings=book.sharedStrings;
  const content=cell?.content;
  const formula=cell?.formula?.text;
  const style=cell?.styleIndex;
  if (!content) return {type:'n',...optionalField('formula', formula),...optionalField('style', style)};
  const result=(type:string,value?:string)=>omitUndefined({type,value,formula,style});
  if (content.kind==='sharedString') return result('inlineStr',strings[content.index ?? -1]?.text ?? '');
  if (content.kind==='inlineString') {
    return result('inlineStr',xlsxInlineText(content.value));

  }
  if (content.kind==='number') return result('n',String(content.value));
  if (content.kind==='boolean') return result('b',content.value ? '1' : '0');
  if (content.kind==='error') return result('e',content.code);
  if (content.kind==='date' && content.iso) return book.workbook.conformance==='strict'
    ? result('d',content.iso) : result('n',String(xlsxIsoDateSerial(content.iso,book.workbook.properties.dateSystem)));
  if (content.kind==='formulaString') return result('str',String(content.value ?? ''));
  return result('n');
}

/** Appends one revision log for the directly edited cells in a committed compound operation. */
export function appendXlsxCompoundRevision(entries:Map<string,Uint8Array>,before:Workbook,after:Workbook,
  changedNodeIds:readonly string[],identity:unknown):readonly string[] {
  const history=before.workbook.revisionHistory;
  const previous=history?.headers;
  if (!history || !previous?.trackRevisions || !previous.keepChangeHistory) return [];
  if (!isStamp(identity)) throw new TypeError('工作簿复合修订身份或时间无效。');
  if (history.batches.some(batch=>batch.id.toUpperCase()===identity.guid.toUpperCase()))
    throw new Error('工作簿中已有同一复合修订身份。');
  const ids=new Set(changedNodeIds);
  const affected=after.workbook.sheets.flatMap(sheet=>{
    const prefix='xlsx:cell:'+sheet.id+':';
    const references=[...ids].filter(id=>id.startsWith(prefix)).map(id=>id.slice(prefix.length));
    if (!references.length) return [];
    const original=new Map(before.worksheets.get(sheet.id)?.cells.map(cell=>[cell.reference,cell]));
    const next=new Map(after.worksheets.get(sheet.id)?.cells.map(cell=>[cell.reference,cell]));
    return references.flatMap(reference=>{
      const oc=cellState(original.get(reference),before),nc=cellState(next.get(reference),after);
      return oc.type===nc.type && oc.value===nc.value && oc.formula===nc.formula && oc.style===nc.style
        ? [] : [{sheet:sheet.sheetId,reference,oc,nc}];
    });
  });
  if (!affected.length) return [];
  // Both header limits are optional. Include nested records when allocating
  // ids, even if an older producer omitted the interval or revisionId.
  let maximum=previous.revisionId;
  function visit(records:XlsxWorkbookRevisionHistory['batches'][number]['records']) {
    for (const record of records) {
      maximum=Math.max(maximum,record.revisionId ?? 0);
      visit(record.changes);
    }
  }
  for (const batch of history.batches) {
    maximum=Math.max(maximum,batch.maxRevisionId ?? 0);
    visit(batch.records);
  }
  const first=maximum+1;
  const last=first+affected.length-1;
  if (last>0xFFFFFFFF || previous.version>=0x7FFFFFFF) throw new Error('工作簿修订序号超出了可保存的范围。');
  const { profile }=inspectXlsxPackage(entries);
  const ns=profile.spreadsheetml;
  const headerPart=previous.partPath;
  const document=readXlsxPartTree(entries, headerPart);
  const root=firstOoxmlElement(document,ns,'headers');
  if (!root) throw new Error('无法读取原生工作簿修订表。');
  const node=(name:string,attributes:Record<string,string>={},children:OoxmlXmlNode[]=[]):OoxmlXmlElement=>({kind:'element',
    name:ooxmlName(root.name.prefix,name,ns),attributes:Object.entries(attributes).map(([name,value])=>({name:key(name),value})),children});
  const copyCell=(part:'oc'|'nc',reference:string,cell:CellState)=>{
    const children: ReturnType<typeof node>[]=[];
    if (cell.formula) children.push(node('f',{},[{kind:'text',value:cell.formula}]));
    if (cell.type==='inlineStr' && cell.value!==undefined) {
      const value=node('t',{},[{kind:'text',value:cell.value}]);
      if (cell.value.trim()!==cell.value) setOoxmlAttribute(value,ooxmlName('xml','space',OOXML_NAMESPACE.xml),'preserve');
      children.push(node('is',{},[value]));
    } else if (cell.value!==undefined) children.push(node('v',{},[{kind:'text',value:cell.value}]));
    return node(part,{r:reference,...(cell.type!=='n'?{t:cell.type}:{}),...(cell.style!==undefined?{s:String(cell.style)}:{})},children);
  };
  const changes=affected.map(({sheet,reference,oc,nc},index)=>node('rcc',{rId:String(first+index),sId:String(sheet),
    ...(oc.style!==nc.style?{s:'1'}:{})},[
    copyCell('oc',reference,oc),copyCell('nc',reference,nc),
  ]));
  const log=node('revisions',{},changes);
  if (root.name.prefix) setOoxmlAttribute(log,ooxmlName('xmlns',root.name.prefix,OOXML_NAMESPACE.xmlns),ns);
  else setOoxmlAttribute(log,ooxmlName('','xmlns',OOXML_NAMESPACE.xmlns),ns);
  const logName=`echo-revision-${identity.guid.slice(1,-1).toLowerCase()}.xml`;
  const logPart=path.join(path.dirname(headerPart),logName);
  if (entries.has(logPart)) throw new Error('工作簿中已有同一复合修订身份。');
  const outgoing=readXlsxPackageGraph(entries).relationshipSets.find(set=>set.sourcePart===headerPart)?.relationships ?? [];
  const used=new Set(outgoing.map((item:{id:string})=>item.id));
  let rId='rIdEchoRevision'+first;
  for (let suffix=1;used.has(rId);suffix++) rId='rIdEchoRevision'+first+'_'+suffix;
  const sheets=after.workbook.sheets;
  const map=node('sheetIdMap',{count:String(sheets.length)},sheets.map(sheet=>node('sheetId',{val:String(sheet.sheetId)})));
  // Retired sheet identifiers must not become available again.
  const nextSheetId=Math.max(history.batches.at(-1)?.maxSheetId ?? 1,
    sheets.reduce((max,sheet)=>Math.max(max,sheet.sheetId+1),1));
  if (nextSheetId>0xFFFFFFFF) throw new Error('工作表修订标识超出了可保存的范围。');
  const header=node('header',{guid:identity.guid,dateTime:identity.dateTime,maxSheetId:String(nextSheetId),
    userName:identity.author,minRId:String(first),maxRId:String(last)},[map]);
  setOoxmlAttribute(header,ooxmlName('xmlns','rEcho',OOXML_NAMESPACE.xmlns),profile.relationshipAttributes);
  setOoxmlAttribute(header,ooxmlName('rEcho','id',profile.relationshipAttributes),rId);
  const extension=firstOoxmlElement(root,ns,'extLst');
  root.children.splice(extension ? root.children.indexOf(extension) : root.children.length,0,header);
  setOoxmlAttribute(root,key('lastGuid'),getOoxmlAttribute(root,undefined,'guid'));
  setOoxmlAttribute(root,key('guid'),identity.guid);
  setOoxmlAttribute(root,key('version'),String(previous.version+1));
  setOoxmlAttribute(root,key('revisionId'),String(last));
  setOoxmlAttribute(root,key('diskRevisions'),'1');
  writeXlsxPartTree(entries, headerPart, document);
  writeXlsxPartTree(entries, logPart, {children:[log]});
  updateOoxmlRelationships(entries,headerPart,{upsert:[{id:rId,type:profile.documentRelationships+'/revisionLog',target:logName,targetMode:'Internal'}]}, xlsxPartDrafts(entries));
  updateOoxmlContentTypes(entries,{overrides:{[logPart]:reviewLogContentType}}, xlsxPartDrafts(entries));
  const relation=path.join(path.dirname(headerPart),'_rels',path.basename(headerPart)+'.rels');
  return ['[Content_Types].xml',headerPart,logPart,relation];
}
