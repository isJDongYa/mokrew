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
import { childOoxmlElements, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { parseXlsxCellRangeReference } from './cellReference.js';
import { decodeSpreadsheetText, encodeSpreadsheetText } from './spreadsheetText.js';
import { ensureExtensionNamespace, layoutBoolean } from './layoutAttributes.js';
import { XLSX_IGNORED_ERROR_BOOLEAN_FIELDS, ignoredErrorFlags } from './worksheetReview.js';
import { xlsxWorksheetChildOrder } from './worksheetSchema.js';
import type { XmlElement as Element } from './xmlMappedFields.js';

const x14=ns.spreadsheet2010DataValidation,xm=ns.excel2006Main;
export const ids={protectedRanges:'{FC87AEE6-9EDD-4A0A-B7FB-166176984837}',ignoredErrors:'{01252117-D84E-4E92-8308-4BE1C098FCBB}'};
type Kind=keyof typeof ids;
const minimumRefs=8192;
const errorFlags:readonly string[]=XLSX_IGNORED_ERROR_BOOLEAN_FIELDS;
const make=(prefix:string,key:string,uri:string)=>ooxmlElement(ooxmlName(prefix,key,uri));
const plain=(key:string)=>ooxmlName('',key,'');
const attr=(item:Element,key:string):string|undefined=>getOoxmlAttribute(item,'',key);
const nodes=(item:Element|undefined,uri?:string,key?:string):Element[]=>item?childOoxmlElements(item,uri,key):[];
const text=(item:Element)=>item.children.flatMap(node=>node.kind==='text'||node.kind==='cdata'?[node.value]:[]).join('').trim();
const remove=(parent:Element,item:Element)=>parent.children.splice(parent.children.indexOf(item),1);
const invalid=(message:string):never=>{throw new Error('XLSX x14 '+message)};
const bool=(item:Element,key:string)=>{
  const raw=attr(item,key)?.trim();
  if(raw===undefined || raw==='0' || raw==='false')return false;
  if(raw==='1' || raw==='true')return true;
  return invalid('invalid boolean '+key);
};
function check(item:Element,allowed:readonly string[],simple=false) {
  if(!simple && text(item))invalid('unexpected character data in '+item.name.localName);
  for(const {name} of item.attributes){
    if((!name.namespaceUri && !allowed.includes(name.localName)) || name.namespaceUri===x14 || name.namespaceUri===xm ||
      (name.namespaceUri===ns.spreadsheetMisleadingFormat && name.localName==='misleadingFormat' &&
        item.name.localName!=='ignoredError'))invalid('unexpected '+item.name.localName+'@'+name.localName);
  }
}
function locate(root:Element,kind:Kind){
  const main=root.name.namespaceUri;
  const list=nodes(root,main,'extLst')[0];
  const ext=nodes(list,main,'ext').find(child=>attr(child,'uri')?.toUpperCase()===ids[kind]);
  const container=nodes(ext,x14,kind)[0];
  if(ext && (!container || nodes(ext).length!==1))invalid('incorrect '+kind+' payload');
  return {list,ext,container};
}
function rangeNode(item:Element) {
  const [node,...extra]=nodes(item);
  if(!node || extra.length || node.name.namespaceUri!==xm || node.name.localName!=='sqref' || nodes(node).length)
    return invalid(item.name.localName+' needs one xm:sqref text list');
  return node;
}
function parseRefs(value:string) {
  if(!value || value==='#REF!')return [];
  const refs=value.split(/\s+/u);
  if(refs.length>=2147483647)invalid('xm:sqref exceeds the reference count limit');
  return refs.map(ref=>parseXlsxCellRangeReference(ref.split(':').map(cell=>
    cell.replace(/^\$?([a-z]+)\$?([1-9]\d*)$/iu,'$1$2')).join(':')).reference);
}
function scope(item:Element) {
  const node=rangeNode(item);
  check(node,['edited','split','adjust','adjusted'],true);
  const adjusted=bool(node,'adjusted'),adjust=bool(node,'adjust');
  if(adjusted && !adjust)invalid('adjusted requires adjust on xm:sqref');
  const raw=text(node);
  const ranges=Object.freeze(parseRefs(raw));
  return {source:'x14' as const,ranges,...(raw==='#REF!' && {deletedReference:true}),
    referenceFlags:Object.freeze({adjust,adjusted,split:bool(node,'split'),edited:bool(node,'edited')})};
}

function verifierOf(item:Element) {
  const password=attr(item,'password')?.trim();
  const algorithm=attr(item,'algorithmName'),hash=attr(item,'hashValue'),salt=attr(item,'saltValue'),spin=attr(item,'spinCount');
  const count=[algorithm,hash,salt,spin].filter(value=>value!==undefined).length;
  if(password!==undefined){
    if(count || !/^[0-9a-f]{4}$/iu.test(password))invalid('invalid or ambiguous protectedRange password');
    if(password==='0000')return;
    return Object.freeze({kind:'legacy' as const,hash:password.toUpperCase()});
  }
  if(!count)return;
  if(!algorithm?.trim() || !hash || !salt || !spin || !/^\+?\d+$/u.test(spin.trim()) || Number(spin)>10000000)
    return invalid('incomplete protectedRange verifier or invalid spinCount');
  const binary=(raw:string)=>{
    const clean=raw.replace(/[ \t\r\n]/gu,'');
    if(!clean || !/^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/u.test(clean))
      invalid('invalid protectedRange base64');
    if(Buffer.from(clean,'base64').toString('base64')!==clean)invalid('invalid protectedRange base64 padding');
    return clean;
  };
  return Object.freeze({kind:'modern' as const,algorithm:decodeSpreadsheetText(algorithm),
    hash:binary(hash),salt:binary(salt),spinCount:Number(spin)});
}

type Protected=import('./spreadsheetTypes.js').XlsxProtectedRangeModel;
type Ignored=import('./spreadsheetTypes.js').XlsxIgnoredErrorModel;
export function x14ReviewData(root:Element,sheetId:string,baseRanges:readonly Protected[],baseErrors:readonly Ignored[]) {
  const protectedGroup=locate(root,'protectedRanges').container;
  const ignoredGroup=locate(root,'ignoredErrors').container;
  if(!protectedGroup && !ignoredGroup)return {protectedRanges:baseRanges,ignoredErrors:baseErrors};
  const names=new Set(baseRanges.map(range=>range.name.toLocaleLowerCase('en-US')));
  const records=nodes(protectedGroup);
  if(protectedGroup){
    check(protectedGroup,[]);
    if(!records.length || records.length>=2**31)invalid('invalid protectedRanges count');
  }
  const added=records.map((item,i)=>{
    if(item.name.namespaceUri!==x14 || item.name.localName!=='protectedRange')invalid('unexpected protectedRanges child');
    check(item,['password','algorithmName','hashValue','saltValue','spinCount','name','securityDescriptor']);
    const name=decodeSpreadsheetText(attr(item,'name')??'');
    if(Array.from(name).length>255 || !/^[\p{L}\p{Nl}_\\][\p{L}\p{Nl}\p{Nd}\p{Zs}_\\?.]*$/u.test(name))
      invalid('invalid protectedRange name');
    const key=name.toLocaleLowerCase('en-US');
    if(names.has(key))invalid('duplicate protectedRange name');
    names.add(key);
    const verifier=verifierOf(item);
    const descriptor=attr(item,'securityDescriptor');
    return Object.freeze({id:sheetId+':x14:protected-range:'+i,index:baseRanges.length+i,name,...scope(item),
      ...(verifier && {verifier}),securityDescriptors:Object.freeze(descriptor===undefined?[]:[descriptor])});
  });
  if(ignoredGroup)check(ignoredGroup,[]);
  const errors=nodes(ignoredGroup);
  if(errors.at(-1)?.name.namespaceUri===x14 && errors.at(-1)?.name.localName==='extLst'){
    const tail=errors.pop();
    if (!tail) throw new Error('Missing XLSX review extension list');
    check(tail,[]);
    for(const ext of nodes(tail)){
      // CT_ExtensionList is defined in the base SpreadsheetML namespace.
      if(ext.name.namespaceUri!==ns.spreadsheetml || ext.name.localName!=='ext' ||
        nodes(ext).length!==1)invalid('invalid ignoredErrors extLst');
      check(ext,['uri']);
    }
  }
  const more=errors.map((item,i)=>{
    if(item.name.namespaceUri!==x14 || item.name.localName!=='ignoredError')invalid('invalid ignoredErrors order or child');
    check(item,errorFlags);
    const range=scope(item);
    // MS-XLSX 2.6.54 counts ST_Ref items in each CT_Sqref list (2.7.2).
    if(range.ranges.length<minimumRefs)invalid('ignoredError requires at least 8192 references per xm:sqref');
    return Object.freeze({id:sheetId+':x14:ignored-error:'+i,index:baseErrors.length+i,...range,
      ...layoutBoolean(item,'misleadingFormat'),...ignoredErrorFlags(key=>bool(item,key))});
  });
  return {protectedRanges:Object.freeze([...baseRanges,...added]),ignoredErrors:Object.freeze([...baseErrors,...more])};
}


function ensureContainer(root:Element,kind:Kind) {
  const main=root.name.namespaceUri;
  const current=locate(root,kind);
  if(current.container)return current.container;
  const list:Element=current.list??make(root.name.prefix,'extLst',main);
  if(!current.list)root.children.push(list);
  const ext:Element=make(list.name.prefix,'ext',main);
  setOoxmlAttribute(ext,plain('uri'),ids[kind]);
  const prefix=ensureExtensionNamespace(root,x14,'x14',[list]);
  const container:Element=make(prefix,kind,x14);
  ext.children.push(container);
  list.children.push(ext);
  return container;
}
function cleanup(root:Element,kind:Kind) {
  const {container,ext,list}=locate(root,kind);
  if(!container || !ext || !list || nodes(container).length)return;
  remove(list,ext);
  if(!nodes(list).length)remove(root,list);
}
type RecordEdit = {source?:string;ranges:string[];name?:string;securityDescriptors?:string[];
  verifier?:{kind:string;hash:string;algorithm?:string;salt?:string;spinCount?:number}|null;misleadingFormat?:boolean;
  [field:string]:unknown};

// The two public commands replace a collection. Match existing entries by
// their native identity, never by array position, when preserving XML flags.
export function partitionReviewEdit(root:Element,kind:Kind,input:RecordEdit[]|null) {
  const prior=locate(root,kind).container;
  const records=nodes(prior,x14,kind==='protectedRanges'?'protectedRange':'ignoredError');
  const originals=new Map<string,Element[]>();
  for(const item of records){
    const key=kind==='protectedRanges' ? decodeSpreadsheetText(attr(item,'name')??'').toLowerCase()
      : parseRefs(text(rangeNode(item))).join(' ');
    if(!originals.has(key))originals.set(key,[]);
    originals.get(key)?.push(item);
  }
  const ordinary:RecordEdit[]=[];
  const replacements:Element[]=[];
  for(const edit of input??[]){
    const ranges=parseRefs(edit.ranges.join(' ').trim());
    const key=kind==='protectedRanges'?(edit.name??'').toLowerCase():ranges.join(' ');
    const source=originals.get(key)?.shift();
    if(!source && edit.source!=='x14'){
      ordinary.push(edit);
      continue;
    }
    if(kind==='ignoredErrors' && ranges.length<minimumRefs)invalid('ignoredError requires at least 8192 references per xm:sqref');
    const container=ensureContainer(root,kind);
    const tag=kind==='protectedRanges'?'protectedRange':'ignoredError';
    const item:Element=source??make(container.name.prefix,tag,x14);
    const {list,ext}=locate(root,kind);
    if (!list || !ext) throw new Error('Missing XLSX review extension');
    const chain=[list,ext,container,item];
    const ref:Element=source ? rangeNode(source) :
      make(ensureExtensionNamespace(root,xm,'xm',chain),'sqref',xm);
    ref.children=[{kind:'text',value:ranges.join(' ')}];
    if(!source)item.children.push(ref);
    if(kind==='protectedRanges'){
      if (!edit.name) throw new Error('Missing XLSX protected range name');
      setOoxmlAttribute(item,plain('name'),encodeSpreadsheetText(edit.name));
      if(edit.securityDescriptors){
        if(edit.securityDescriptors.length>1)invalid('protectedRange permits one securityDescriptor');
        setOoxmlAttribute(item,plain('securityDescriptor'),edit.securityDescriptors[0]);
      }
      if(edit.verifier!==undefined){
        const verifier=edit.verifier;
        if(verifier?.kind==='legacy' && (!source || attr(source,'password')?.toUpperCase()!==verifier.hash.toUpperCase()))
          invalid('legacy verifier creation is unsupported');
        for(const key of ['password','algorithmName','hashValue','saltValue','spinCount'])setOoxmlAttribute(item,plain(key),undefined);
        if(verifier?.kind==='legacy')setOoxmlAttribute(item,plain('password'),verifier.hash);
        else if(verifier){
          if (!verifier.algorithm) throw new Error('Missing XLSX password algorithm');
          setOoxmlAttribute(item,plain('algorithmName'),encodeSpreadsheetText(verifier.algorithm));
          setOoxmlAttribute(item,plain('hashValue'),verifier.hash);
          setOoxmlAttribute(item,plain('saltValue'),verifier.salt);
          setOoxmlAttribute(item,plain('spinCount'),String(verifier.spinCount));
        }
      }
    }else{
      for(const field of errorFlags)setOoxmlAttribute(item,plain(field),edit[field]===undefined?undefined:edit[field]?'1':'0');
      if(edit.misleadingFormat!==undefined){
        const uri=ns.spreadsheetMisleadingFormat;
        const prefix=item.attributes.find(({name})=>name.namespaceUri===uri && name.localName==='misleadingFormat')
          ?.name.prefix??ensureExtensionNamespace(root,uri,'x19',chain);
        setOoxmlAttribute(item,ooxmlName(prefix,'misleadingFormat',uri),edit.misleadingFormat?'1':'0');
      }
    }
    replacements.push(item);
  }
  const {container}=locate(root,kind);
  if(container){
    container.children=[...replacements,...container.children.filter(item=>item.kind!=='element'||!records.includes(item))];
    cleanup(root,kind);
  }
  return ordinary.length?ordinary:null;
}

function migrateIgnored(root:Element,item:Element,ref:Element,ranges:readonly string[]) {
  // The baseline has no place to store CT_Sqref edit history. Refuse any
  // lossy conversion instead of silently dropping it when a list shrinks.
  if(ref.attributes.some(({name,value})=>name.namespaceUri!==ns.xmlns &&
    (name.namespaceUri || !['false','0'].includes(value.trim()))))invalid('cannot migrate xm:sqref flags to ignoredError');
  const main=root.name.namespaceUri;
  let base=nodes(root,main,'ignoredErrors')[0];
  if(!base){
    base=make(root.name.prefix,'ignoredErrors',main);
    const at=root.children.findIndex(child=>child.kind==='element' && child.name.namespaceUri===main &&
      (xlsxWorksheetChildOrder(child.name.localName)??Infinity)>(xlsxWorksheetChildOrder('ignoredErrors')??Infinity));
    root.children.splice(at<0?root.children.length:at,0,base);
  }
  const moved:Element=make(base.name.prefix,'ignoredError',main);
  setOoxmlAttribute(moved,plain('sqref'),ranges.join(' '));
  for(const {name,value} of item.attributes){
    if(name.namespaceUri===ns.xmlns)continue;
    if(name.namespaceUri && name.namespaceUri!==ns.spreadsheetMisleadingFormat)
      invalid('cannot safely migrate a foreign ignoredError attribute');
    const target=name.namespaceUri ?
      ooxmlName(ensureExtensionNamespace(root,name.namespaceUri,'x19',[base]),name.localName,name.namespaceUri):name;
    setOoxmlAttribute(moved,target,value);
  }
  const tail=nodes(base,main,'extLst')[0];
  base.children.splice(tail ? base.children.indexOf(tail):base.children.length,0,moved);
}

// A rule may cross from x14 into the base vocabulary as its reference
// count shrinks. Rebase native records first, never the newly moved copy.
export function rebaseReviewScopes(root:Element,rebase:(refs:string[])=>readonly string[]) {
  const main=root.name.namespaceUri;
  for(const kind of ['protectedRanges','ignoredErrors'] as const){
    const tag=kind==='protectedRanges'?'protectedRange':'ignoredError';
    const base=nodes(root,main,kind)[0];
    if(base){
      for(const item of nodes(base,main,tag)){
        const value=attr(item,'sqref');
        if(!value?.trim())return invalid('missing '+tag+' sqref');
        const refs=rebase(value.trim().split(/\s+/u));
        if(!refs.length)remove(base,item);
        else if(refs.join(' ')!==value)setOoxmlAttribute(item,plain('sqref'),refs.join(' '));
      }
    }
    const container=locate(root,kind).container;
    const items=nodes(container,x14,tag);
    if(container)for(const item of items){
      const ref=rangeNode(item);
      const original=parseRefs(text(ref));
      if(!original.length)continue;
      const ranges=rebase(original);
      if(ranges.join(' ')===original.join(' '))continue;
      if(!ranges.length)remove(container,item);
      else if(kind==='ignoredErrors' && ranges.length<minimumRefs){
        migrateIgnored(root,item,ref,ranges);
        remove(container,item);
      }else ref.children=[{kind:'text',value:ranges.join(' ')}];
    }
    if(items.length)cleanup(root,kind);
    if(base&&!nodes(base,main,tag).length){
      if(nodes(base).length)invalid('cannot drop extension data from empty '+kind);
      remove(root,base);
    }
  }
}
