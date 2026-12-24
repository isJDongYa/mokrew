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
import { documentElement } from './xmlNodes.js';
import { itemAt } from '@mokrew/contracts/field-values';
import type { OoxmlXmlDocument } from '@mokrew/document/opc/ooxml/index';
import { OOXML_NAMESPACE as ns, SUPPORTED_XLSX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { attr, children, type Element, type Issue } from './linkedExtension.js';
import { parseXlsxAutoFilter, parseXlsxFilterRange, parseXlsxSortState } from './filter.js';

const x14=ns.spreadsheet2010DataValidation, mc=ns.markupCompatibility;
const supported=new Set(['iconFilter','customFilters','filter','sortCondition']);
const parts:Record<string,string[]>={
  worksheet:['autoFilter','sortState','customSheetViews'],customSheetViews:['customSheetView'],
  customSheetView:['autoFilter'],table:['autoFilter','sortState'],
  queryTable:['queryTableRefresh'],queryTableRefresh:['sortState'],
  pivotTableDefinition:['filters'],filters:['filter'],filter:['autoFilter']
};
type Pick = Parameters<NonNullable<NonNullable<Parameters<typeof processMarkupCompatibility>[2]>['onAlternate']>>[0];
type Item={partPath:string;host:string;element:string;fallback:string|null;selected:number;reference?:string;columnId?:number};
export type FilterBranches={items:readonly Item[];issues:readonly Issue[]};

export function isExtendedFilterNode(node:Element) {
  return node.name.namespaceUri===x14&&supported.has(node.name.localName);
}

// Keep the namespace environment of the part (Requires is a prefix list).
// Never serialize this projection over a source containing alternate branches.
export function selectedFilterChild(root:Element,source:Element|undefined):Element|undefined {
  if(!source)return;
  const doc=processMarkupCompatibility({kind:'document',children:[{...root,children:[source]}]},SUPPORTED_XLSX_NAMESPACES);
  return children(documentElement(doc))[0];
}

// Inspect only the host paths from MS-XLSX 2.2.4.5, .7, .10 and .12.
// This avoids projecting sheetData twice or interpreting opaque extLst payloads.
function focus(root:Element,main:string):Element {
  const names=parts[root.name.localName]??[];
  return {...root,children:children(root,main).filter(c=>names.includes(c.name.localName)).map(c=>
    ['autoFilter','sortState'].includes(c.name.localName)?c:focus(c,main))};
}

export function inspectFilterAlternates(partPath:string,root:Element,main:string):FilterBranches {
  const host=root.name.localName,items:Item[]=[],issues:Issue[]=[];
  const problem=(reason:string)=>issues.push({partPath,relationshipId:'',severity:'error',reason});
  if(root.name.namespaceUri!==main||!['worksheet','table','queryTable','pivotTableDefinition'].includes(host))
    return {items,issues};
  const picks=new Map<Element,Pick>();
  const active=new Set<Element>();
  const tree=focus(root,main);
  try{
    const doc:OoxmlXmlDocument={kind:'document',children:[tree]};
    const projected=processMarkupCompatibility(doc,SUPPORTED_XLSX_NAMESPACES,{
      validateOrder:true,
      onAlternate:(pick:Pick,node:Element)=>picks.set(node,pick),
      onElement:(node:Element)=>active.add(node)
    });
    function inspect(parent:Element,reference?:string,columnId?:number) {
      const code=parent.name.localName;
      if(code==='extLst')return;
      if(code==='autoFilter'||code==='sortState')reference=attr(parent,'ref');
      if(code==='filterColumn')columnId=Number(attr(parent,'colId'));
      for(const node of children(parent)){
        const pick=picks.get(node);
        if(!pick){
          if(active.has(node)&&isExtendedFilterNode(node))problem('x14 '+node.name.localName+' requires AlternateContent');
          if(active.has(node)&&node.name.namespaceUri===main)inspect(node,reference,columnId);
          continue;
        }

        const choices=children(node,mc,'Choice');
        const fallbacks=children(node,mc,'Fallback');
        const choice=typeof pick.selected==='number'?choices[pick.selected]:undefined;
        if(!choice||typeof pick.selected!=='number')continue;
        const payload=children(choice);
        const first=payload[0];
        if(!first)continue;
        const list=first.name.namespaceUri===main&&first.name.localName==='filters';
        const isList=list&&children(first,x14,'filter').length>0;
        if(!isList&&!payload.some(isExtendedFilterNode)){
          for(const child of payload)if(active.has(child)&&child.name.namespaceUri===main)inspect(child,reference,columnId);
          continue;
        }
        const name=isList?'filter':first.name.localName;
        const single=name==='filter'&&!isList;
        const expected=name==='sortCondition'?'sortState':single?'filters':'filterColumn';
        const fallbackName=name==='sortCondition'?'sortCondition':single?'filter':'customFilters';
        const optional=single||name==='customFilters';
        const fallback=fallbacks[0]?children(fallbacks[0]):[];
        const required=itemAt(pick.choices, pick.selected).requires;
        if(!required.some(r=>r.namespace===x14)||payload.length!==1||code!==expected||
            (isList&&children(first,main,'filter').length>0)){
          problem('Invalid x14 '+name+' Choice or host');
          continue;
        }
        const siblings=children(node);
        if(siblings.length!==choices.length+fallbacks.length||fallbacks.length>1||
          (fallbacks.length&&siblings.at(-1)!==fallbacks[0])||(!optional&&!fallback.length)||
          fallback.length>1||fallback.some(e=>e.name.namespaceUri!==main||e.name.localName!==fallbackName)){
          problem('Invalid x14 '+name+' Fallback');
          continue;
        }
        items.push({partPath,host,element:name,selected:pick.selected,fallback:fallback[0]?.name.localName??null,
          ...(reference?{reference}:{}),...(columnId===undefined?{}:{columnId})});
      }
    }
    inspect(tree);
    // Run the same parser for both consumers, including pivot and query scopes
    // which do not use the worksheet parser. A missing optional fallback is legal.
    function parse(node:Element) {
      if(node.name.localName==='autoFilter')parseXlsxAutoFilter(node,main,partPath);
      else if(node.name.localName==='sortState')parseXlsxSortState(node,main,partPath);
      else for(const c of children(node,main))parse(c);
    }
    parse(documentElement(projected));
    if(items.length){
      const legacy=new Set<string>(SUPPORTED_XLSX_NAMESPACES);
      legacy.delete(x14);
      const fallback=processMarkupCompatibility(doc,legacy,{opaqueSpreadsheetExtensions:true,ignorePreservation:true});
      parse(documentElement(fallback));
    }
  }catch(e){problem(e instanceof Error?e.message:String(e));}
  return {items,issues};
}

export function rebaseSortAlternates(state:Element,main:string,transform:(key:string)=>string|undefined) {
  for(const wrapper of children(state,mc,'AlternateContent')){
    const branches=children(wrapper).flatMap(c=>children(c));
    if(!branches.some(e=>e.name.namespaceUri===x14&&e.name.localName==='sortCondition'))continue;
    const keys=branches.map(condition=>{
      if(condition.name.localName!=='sortCondition'||![main,x14].includes(condition.name.namespaceUri))
        throw new Error('XLSX cannot move an unknown sort branch');
      const ref=parseXlsxFilterRange(attr(condition,'ref')).reference;
      return {condition,ref,next:transform(ref)};
    });
    if(keys.every(k=>!k.next))state.children.splice(state.children.indexOf(wrapper),1);
    else for(const {condition,ref,next} of keys){
      if(!next)throw new Error('XLSX cannot delete a key from only one sort branch');
      if(next!==ref)setOoxmlAttribute(condition,ooxmlName('','ref',''),next);
    }
  }
}
