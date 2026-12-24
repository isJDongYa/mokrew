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
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { readXlsxPartTree, writeXlsxPartTree } from '../opc/partTrees.js';
import { childOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import { rewriteFormulaHost } from './formulaHosts.js';
import { sheetRange } from '@mokrew/document/sheet-layout';
import { attr, children, text, type Element } from './linkedExtension.js';
import { parseXlsxFormula } from './formulaLanguage.js';
import { formatXlsxCellReference } from './cellReference.js';

export const pivotDataSource='http://schemas.microsoft.com/office/spreadsheetml/2025/pivotDataSource';
const xm='http://schemas.microsoft.com/office/excel/2006/main';
type Host = 'pivotCacheDefinition'|'cacheSource';
export type PivotDynamicSource={host:Host}&({kind:'anchor';ref:string}|{kind:'formula';formula:string}|{kind:'empty'});
type Cache={partPath:string;cacheId?:number;source:{sheetName?:unknown};dynamicSource?:PivotDynamicSource};
const match=(e:Element)=>e.name.namespaceUri===pivotDataSource&&e.name.localName==='pivotCacheDataSource';
function fail(why:string):never {throw new Error('XLSX pivotCacheDataSource: '+why)}

// [MS-XLSX] §2.6.267 specifies mutual exclusion but no required member.
// An empty declaration leaves the normal worksheetSource in effect.
function source(node:Element,host:Host):PivotDynamicSource{
  if(node.attributes.some(({name})=>name.namespaceUri!==ns.xmlns&&(name.namespaceUri||name.localName!=='ref'))||
     /[^\t\r\n ]/u.test(text(node)))fail('unexpected attribute or text');
  const ref=attr(node,'ref');
  const body=children(node);
  if(body.length>1||body.some(child=>child.name.namespaceUri!==xm||child.name.localName!=='f'))fail('expected one xm:f');
  if(ref!==undefined){
    if(body.length)fail('ref and xm:f are mutually exclusive');
    const range=sheetRange(ref);
    if(!range||!/^\$?[A-Za-z]{1,3}\$?[1-9][0-9]*$/u.test(ref))fail('ref requires one cell');
    return {host,kind:'anchor',ref:formatXlsxCellReference(range.start)};
  }
  if(!body.length)return {host,kind:'empty'};
  const child=itemAt(body, 0);
  const formula=text(child);
  if(children(child).length||child.attributes.some(({name})=>name.namespaceUri!==ns.xmlns)||!formula.trim())
    fail('invalid xm:f');
  try{parseXlsxFormula(formula)}catch{fail('invalid source formula')}
  return {host,kind:'formula',formula};
}

export function pivotDynamicSource(root:Element,relationshipNamespace:string) {
  const main=root.name.namespaceUri;
  const cacheSource=children(root,main,'cacheSource')[0];
  const sheet=cacheSource&&children(cacheSource,main,'worksheetSource')[0];
  let result:PivotDynamicSource|undefined;
  const pending=[root];
  while(pending.length){
    const owner=pending.pop();
    if (!owner) break;
    for(const part of children(owner)){
      if(match(part))fail('missing extension host');
      if(part.name.namespaceUri!==main)continue;
      if(part.name.localName!=='extLst'){
        if(part.name.localName!=='sharedItems'&&part.children.length)pending.push(part);
        continue;
      }
      for(const ext of children(part)){
        if(match(ext))fail('missing ext');
        const payload=children(ext);
        const found=payload.find(match);
        if(!found)continue;
        if(result||owner!==root&&owner!==cacheSource||children(owner,main,'extLst').length!==1||
           ext.name.namespaceUri!==main||ext.name.localName!=='ext'||payload.length!==1||text(ext).trim())fail('host or duplicate');
        if(!cacheSource||attr(cacheSource,'type')!=='worksheet'||sheet&&attr(sheet,'id',relationshipNamespace)!==undefined||
           owner===cacheSource&&sheet)fail('requires a local worksheet source');
        result=source(found,owner===root?'pivotCacheDefinition':'cacheSource');
        if(result.kind==='anchor'&&(!sheet||!attr(sheet,'sheet')))fail('anchor has no worksheet');
      }
    }
  }
  return result&&Object.freeze(result);
}

export function validatePivotDynamicAnchors(data:{pivotCacheDefinitions:readonly Cache[]},sheetName:string,
    cells:readonly {reference:string;formula?:{kind:string;dynamicMetadata?:unknown}}[]){
  for(const cache of data.pivotCacheDefinitions){
    const input=cache.dynamicSource;
    if(input?.kind!=='anchor'||String(cache.source.sheetName).toLowerCase()!==sheetName.toLowerCase())continue;
    const formula=cells.find(c=>c.reference===input.ref)?.formula;
    if(formula?.kind!=='dynamicArray'||!formula.dynamicMetadata)fail('ref does not identify a dynamic array');
  }
}

export function rewritePivotInput(entries:Parameters<typeof writeXlsxPartTree>[0],path:string,
    input:PivotDynamicSource|undefined,rewrite:(formula:string)=>string){
  if(!input||input.kind==='empty')return;
  const doc=readXlsxPartTree(entries,path);
  const root=childOoxmlElements(doc,undefined,'pivotCacheDefinition')[0] as Element;
  const main=root.name.namespaceUri;
  const parent=input.host==='cacheSource'?children(root,main,'cacheSource')[0]:root;
  const list=parent&&children(parent,main,'extLst')[0];
  const node=list&&children(list,main,'ext').flatMap(e=>children(e)).find(match);
  if(!node)fail('cannot relocate source');
  if(input.kind==='anchor'){
    const a=node.attributes.find(a=>!a.name.namespaceUri&&a.name.localName==='ref');
    if(!a)fail('missing source anchor');
    const next=rewrite(a.value);
    if(next===a.value)return;
    if(!sheetRange(next))fail('cannot delete source anchor');
    a.value=next;
  }else if(!rewriteFormulaHost(children(node,xm,'f')[0],rewrite))return;
  writeXlsxPartTree(entries,path,doc);
}

// Do not expose raw formulas, which may contain paths or private names.
export function *pivotSourceRows(data?:{pivotCacheDefinitions?:readonly Cache[]}){
  for(const cache of data?.pivotCacheDefinitions??[]){
    const input=cache.dynamicSource;
    if(!input)continue;
    yield {kind:'pivot-cache-data-source',cacheId:cache.cacheId,partPath:cache.partPath,namespaceUri:pivotDataSource,
      host:input.host,sourceKind:input.kind,readOnly:true,network:false,execution:'blocked',
      ...(input.kind==='anchor'?{ref:input.ref}:input.kind==='formula'?{formulaLength:input.formula.length}:{})};
  }
}
