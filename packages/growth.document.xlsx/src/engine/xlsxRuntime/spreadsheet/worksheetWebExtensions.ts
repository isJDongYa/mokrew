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
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { childOoxmlElements, getOoxmlAttribute, visitOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import { readXlsxPackageGraph, inspectXlsxPartTree } from '../opc/partTrees.js';
import { parseXlsxFormula, visitXlsxFormula } from './formulaLanguage.js';
import { decodeSpreadsheetText } from './spreadsheetText.js';
import type { XmlElement as Element } from './xmlMappedFields.js';

export const webBindingUri='{F7C9EE02-42E1-4005-9D12-6889AFFD525C}';
export const x15Namespace='http://schemas.microsoft.com/office/spreadsheetml/2010/11/main';
const xm='http://schemas.microsoft.com/office/excel/2006/main';
const we='http://schemas.microsoft.com/office/webextensions/webextension/2010/11';
const wetp='http://schemas.microsoft.com/office/webextensions/taskpanes/2010/11';
const webLink='http://schemas.microsoft.com/office/2011/relationships/webextension';
const webType='application/vnd.ms-office.webextension';
const children=(node:Element,uri?:string,name?:string)=>childOoxmlElements(node,uri,name);
const attr=(node:Element,key:string)=>getOoxmlAttribute(node,'',key);
function invalid(detail:string):never{throw new Error('XLSX webExtensions: '+detail)}
type Entry={id:string;type:string;targetMode:string;resolvedTarget:string};
type Context={entries:ReadonlyMap<string,Uint8Array>;inspection:{parts:{sheets:readonly {partPath:string}[]};
  profile:{documentRelationships:string}}};
type RecordRef={partPath:string;bindingId:string;bindingType:string};

// Follow only package task panes and drawing-owned content extensions.
// Targets and XML bindings are local metadata. Store, snapshot, properties
// and other active content are not evaluated or included in the AST view.
function bindingIndex({entries,inspection}:Context) {
  const graph=readXlsxPackageGraph(entries);
  const links=new Map<string,readonly Entry[]>(graph.relationshipSets.map(set=>[set.sourcePart,set.relationships]));
  const targets=new Set<string>(),bindings=new Map<string,RecordRef[]>();
  const internal=(link:Entry,type:string)=>link.targetMode==='Internal'&&entries.has(link.resolvedTarget)&&
    ooxmlContentTypeForPart(graph.contentTypes,link.resolvedTarget)?.toLowerCase()===type;
  function follow(owner:string,ids:Set<string>){
    for(const link of links.get(owner)??[])if(link.type===webLink&&ids.has(link.id)&&internal(link,webType+'+xml'))
      targets.add(link.resolvedTarget);
  }
  const id=(element:Element)=>getOoxmlAttribute(element,ns.relationshipAttributes,'id');
  for(const link of links.get('')??[]){
    if(link.type!==webLink+'taskpanes'||!internal(link,webType+'taskpanes+xml'))continue;
    const root=childOoxmlElements(inspectXlsxPartTree(entries,link.resolvedTarget),wetp,'taskpanes')[0];
    if(!root)continue;
    const ids=new Set<string>();
    for(const pane of children(root,wetp,'taskpane'))for(const ref of children(pane,wetp,'webextensionref')){
      const key=id(ref);
      if(key)ids.add(key);
    }
    follow(link.resolvedTarget,ids);
  }
  for(const {partPath} of inspection.parts.sheets)for(const link of links.get(partPath)??[]){
    if(link.type!==inspection.profile.documentRelationships+'/drawing'||
      !internal(link,'application/vnd.openxmlformats-officedocument.drawing+xml')||
      !links.get(link.resolvedTarget)?.some(item=>item.type===webLink))continue;
    const ids=new Set<string>();
    visitOoxmlElements(inspectXlsxPartTree(entries,link.resolvedTarget),(node:Element)=>{
      const key=node.name.namespaceUri===we&&node.name.localName==='webextensionref'&&id(node);
      if(key)ids.add(key);
    });
    follow(link.resolvedTarget,ids);
  }
  for(const partPath of targets){
    const root=childOoxmlElements(inspectXlsxPartTree(entries,partPath),we,'webextension')[0];
    if(!root)continue;
    for(const list of children(root,we,'bindings'))for(const binding of children(list,we,'binding')){
      const key=attr(binding,'appref'),bindingId=attr(binding,'id'),bindingType=attr(binding,'type');
      if(key===undefined||bindingId===undefined||bindingType===undefined)continue;
      const records=bindings.get(key)??[];
      records.push({partPath,bindingId,bindingType});
      bindings.set(key,records);
    }
  }
  return bindings;
}

type Formula = ReturnType<typeof parseXlsxFormula>;
const refCalls=new Set(['CHOOSE','IF','INDEX','INDIRECT','OFFSET']);
function reference(node:Formula):boolean{
  if(node.kind==='group')return reference(node.expression);
  if(node.kind==='call')return refCalls.has(node.name);
  if(node.kind==='error')return node.code==='#REF!';
  if(node.kind==='union'||node.kind==='intersection')return reference(node.left)&&reference(node.right);
  return ['axisRange','range','reference','name','structured'].includes(node.kind);
}
function checkFormula(formula:string){
  if(!formula||formula.startsWith('='))invalid('expected a reference formula');
  const value=parseXlsxFormula(formula);
  if(!reference(value))invalid('expected a reference expression');
  visitXlsxFormula(value,(node:Formula)=>{
    if(node.sheetEnd!==undefined)invalid('sheet range is not allowed');
    // Sheet1!A1:B2 is one qualified A1-area. B2 inherits the prefix.
    if(node.kind==='range'&&node.start?.kind==='reference'&&node.end?.kind==='reference'&&node.start.sheet){
      if(node.start.sheetEnd!==undefined||node.end.sheetEnd!==undefined)invalid('sheet range is not allowed');
      return false;
    }
    if((node.kind==='reference'||node.kind==='axisRange')&&!node.sheet)invalid('local cell reference is not allowed');
    return true;
  });
}
function validateContainer(node:Element,attribute?:string){
  if(node.children.some(c=>(c.kind==='text'||c.kind==='cdata')&&c.value.trim())||
     node.attributes.some(a=>!a.name.namespaceUri&&a.name.localName!==attribute))
    invalid('unexpected data on '+node.name.localName);
}
export function worksheetWebBindings(payload:Element,uri:string|undefined,context:Context){
  if(uri?.toUpperCase()!==webBindingUri)invalid('wrong extension URI');
  validateContainer(payload);
  const rows=children(payload);
  if(!rows.length)invalid('at least one binding required');
  const available=bindingIndex(context),seen=new Set<string>();
  const bindings=rows.map(row=>{
    if(row.name.namespaceUri!==x15Namespace||row.name.localName!=='webExtension')invalid('expected webExtension');
    validateContainer(row,'appRef');
    const raw=attr(row,'appRef');
    if(raw===undefined)invalid('missing appRef');
    const appRef=decodeSpreadsheetText(raw);
    if(seen.has(appRef))invalid('duplicate appRef');
    seen.add(appRef);
    const matches=available.get(appRef);
    if(matches?.length!==1)invalid('appRef requires a unique package binding');
    const nodes=children(row),f=nodes[0];
    if(nodes.length!==1||!f||f.name.namespaceUri!==xm||f.name.localName!=='f'||children(f).length||
      f.attributes.some(a=>!a.name.namespaceUri))
      invalid('expected one xm:f');
    const formula=f.children.map(c=>c.kind==='text'||c.kind==='cdata'?c.value:'').join('').trim();
    checkFormula(formula);
    return Object.freeze({appRef,formula,...matches[0]});
  });
  return {bindings:Object.freeze(bindings),readOnly:true,execution:'blocked',network:false};
}
