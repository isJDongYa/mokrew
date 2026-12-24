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
import { omitUndefined, itemAt } from '@mokrew/contracts/field-values';
import { childOoxmlElements, getOoxmlAttribute, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { parseXlsxSequenceOfReferences } from './cellReference.js';
import type { XmlElement as Element } from './xmlMappedFields.js';

const xm='http://schemas.microsoft.com/office/excel/2006/main';
const x14='http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const x12ac='http://schemas.microsoft.com/office/spreadsheetml/2011/1/ac';
const refUri='{B025F937-C7B1-47D3-B67F-A62EFF666E3E}';
const known=new Map([
  ['conditionalFormattings','{78C0D931-6437-407D-A8EE-F0AAD7539E65}'],
  ['dataValidations','{CCE6A557-97BC-4B89-ADB6-D9C93CAAB3DF}'],
  ['sparklineGroups','{05C60535-1F16-4FD2-B633-F4F36F0B64E0}'],
]);
const children=(e:Element|undefined,ns?:string,key?:string)=>e?childOoxmlElements(e,ns,key):[];
const attr=(e:Element,key:string)=>getOoxmlAttribute(e,'',key);
const text=(e:Element)=>e.children.map(c=>c.kind==='text'||c.kind==='cdata'?c.value:'').join('').trim();
function invalid(message:string):never{throw new Error('XLSX worksheet extension: '+message)}
function flag(e:Element,key:string){
  const raw=attr(e,key)?.trim();
  if(raw===undefined)return false;
  if(!['0','1','false','true'].includes(raw))invalid('invalid '+e.name.localName+'@'+key);
  return raw==='true'||raw==='1';
}
function guid(value:string){
  if(!/^\{[A-F\d]{8}(?:-[A-F\d]{4}){3}-[A-F\d]{12}\}$/iu.test(value))invalid('invalid conditional formatting GUID');
  return value.toUpperCase();
}
function marker(rule:Element,ns:string){
  const extensions=children(children(rule,ns,'extLst')[0],ns,'ext')
    .filter(e=>attr(e,'uri')?.toUpperCase()===refUri||children(e,x14,'id').length);
  if(!extensions.length)return;
  const ext=itemAt(extensions, 0),ids=children(ext,x14,'id');
  if(extensions.length!==1||attr(ext,'uri')?.toUpperCase()!==refUri||ids.length!==1||children(ids[0]).length)
    return invalid('expected one x14:id on a cfRule extension');
  return guid(text(itemAt(ids, 0)));
}
function reference(node:Element){
  const kind=node.name.localName;
  if(children(node).length)invalid('unexpected child of xm:'+kind);
  const ranges=parseXlsxSequenceOfReferences(text(node));
  if(kind==='ref'&&(ranges.length!==1||attr(node,'split')!==undefined))invalid('expected one unsplit xm:ref');
  const edited=flag(node,'edited'),adjust=flag(node,'adjust'),adjusted=flag(node,'adjusted');
  if(adjusted&&!adjust)invalid('adjusted requires adjust on xm:'+kind);
  return {kind,ranges,edited,adjusted,adjust,...(kind==='sqref'?{split:flag(node,'split')}:{})};
}
const rangeNode=(item:Element)=>item.name.namespaceUri===xm&&['ref','sqref'].includes(item.name.localName);
// Only an explicit generic reference in an otherwise unknown worksheet
// extension is eligible. Embedded document examples are independent grids.
function generic(payload:Element){
  if(rangeNode(payload))return [payload];
  return children(payload).filter(rangeNode);
}

export function worksheetRulePayloads(root:Element,key:string){
  const ns=root.name.namespaceUri;
  return children(children(root,ns,'extLst')[0],ns,'ext')
    .filter(ext=>attr(ext,'uri')?.toUpperCase()===known.get(key))
    .flatMap(ext=>children(ext,x14,key));
}

export function ruleExtensionDetails(root:Element,payload:Element,uri:string|undefined,opaque:boolean){
  const {localName:name,namespaceUri}=payload.name;
  const expected=namespaceUri===x14&&known.get(name);
  if(!expected){
    if(!opaque)return;
    const refs=generic(payload).map(reference);
    return refs.length?{references:refs}:undefined;
  }
  if(uri?.toUpperCase()!==expected)invalid('wrong URI for '+name);
  const references:ReturnType<typeof reference>[]=[],formulas:{parent:string;formula:string}[]=[];
  const rules:{type?:string;id?:string;priority?:number;link:string;scope?:readonly string[]}[]=[];
  const scan=(item:Element)=>{
    if(item.name.localName==='extLst')return;
    for(const child of children(item)){
      if(rangeNode(child))references.push(reference(child));
      else if(child.name.namespaceUri===xm&&child.name.localName==='f'){
        const formula=text(child);
        if(!formula||formula.startsWith('=')||children(child).length)invalid('invalid xm:f');
        formulas.push({parent:item.name.localName,formula});
      }else if(child.name.namespaceUri===x14)scan(child);
    }
  };
  scan(payload);
  if(name==='conditionalFormattings'){
    const ns=root.name.namespaceUri,baseIds=new Set<string>(),priorities=new Set<number>();
    for(const group of children(root,ns,'conditionalFormatting')){
      for(const rule of children(group,ns,'cfRule')){
        const id=marker(rule,ns);
        if(id&&attr(rule,'type')==='dataBar')baseIds.add(id);
        priorities.add(Number(attr(rule,'priority')));
      }
    }
    const groups=children(payload,x14,'conditionalFormatting');
    if(!groups.length||groups.length!==children(payload).length)invalid('expected conditionalFormatting entries');
    for(const group of groups){
      const scopes=children(group,xm,'sqref');
      if(scopes.length>1)invalid('duplicate conditional formatting sqref');
      const scope=scopes[0]?parseXlsxSequenceOfReferences(text(scopes[0])):undefined;
      const entries=children(group,x14,'cfRule');
      if(entries.length&&scopes.length&&group.children.indexOf(itemAt(scopes, 0))<group.children.indexOf(itemAt(entries,entries.length-1)))
        invalid('conditional formatting sqref precedes cfRule');
      for(const rule of entries){
        const id=attr(rule,'id'),type=attr(rule,'type'),value=attr(rule,'priority');
        const priority=value===undefined?undefined:Number(value);
        if(id!==undefined)guid(id);
        if(priority!==undefined){
          if(!/^\+?\d+$/u.test((value??'').trim())||priority<1||priority>2147483647||priorities.has(priority))
            invalid('invalid or duplicate conditional formatting priority '+value);
          priorities.add(priority);
        }
        // MS-XLSX 2.6.27 explicitly ignores an unmatched or absent id
        // without a priority, and ignores the id on a standalone rule.
        const link=priority!==undefined?'standalone':id&&baseIds.has(id.toUpperCase())?'linked':'ignored';
        if(link==='linked'&&(type!=='dataBar'||children(rule,x14,'dataBar').length!==1))
          invalid('missing linked data bar');
        if(children(rule,xm,'f').length>3)invalid('too many cfRule formulas');
        rules.push(omitUndefined({type,id,priority,link,scope}));
      }
    }
  }
  if(name==='dataValidations'){
    for(const rule of children(payload,x14,'dataValidation')){
      const list=children(rule,x12ac,'list');
      if(list.length&&(!['list','custom'].includes(attr(rule,'type')??'')||children(list[0]).length))
        invalid('invalid quoted list host');
    }
  }
  return {references,formulas,...(rules.length?{rules}:{})};
}

export function rewriteRuleExtensionScopes(root:Element,sequence:(value:string)=>readonly string[]){
  const ns=root.name.namespaceUri;
  for(const ext of children(children(root,ns,'extLst')[0],ns,'ext')){
    const payload=children(ext)[0];
    if(!payload)continue;
    if(payload.name.namespaceUri===x14){
      if(payload.name.localName!=='conditionalFormattings')continue;
      for(const group of children(payload,x14,'conditionalFormatting')){
        const node=children(group,xm,'sqref')[0];
        if(!node)continue;
        const ranges=sequence(text(node));
        if(!ranges.length)payload.children.splice(payload.children.indexOf(group),1);
        else if(ranges.join(' ')!==text(node))node.children=[{kind:'text',value:ranges.join(' ')}];
      }
      if(!children(payload,x14,'conditionalFormatting').length)ext.children.splice(ext.children.indexOf(payload),1);
      continue;
    }
    if(payload.name.namespaceUri===ns)continue;
    for(const node of generic(payload)){
      const ref=reference(node);
      if(!ref.adjust)continue;
      const result=sequence(text(node));
      if(!result.length||ref.kind==='ref'&&result.length!==1)
        invalid('cannot preserve adjusted '+ref.kind+' after grid edit');
      if(result.join(' ')===ref.ranges.join(' '))continue;
      node.children=[{kind:'text',value:result.join(' ')}];
      setOoxmlAttribute(node,ooxmlName('','adjusted',''),'1');
      if(result.length>ref.ranges.length)setOoxmlAttribute(node,ooxmlName('','split',''),'1');
    }
  }
}
