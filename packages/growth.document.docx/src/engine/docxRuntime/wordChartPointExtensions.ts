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
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import {sheetRange, sheetSeriesCell} from '@mokrew/document/sheet-layout';
import { getOoxmlAttribute, setOoxmlAttribute, ooxmlName, OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/index';
import type {NativeElement as Element} from './ast/wordNodes.js';

const c15='http://schemas.microsoft.com/office/drawing/2012/chart';
const c16='http://schemas.microsoft.com/office/drawing/2014/chart';
const numericCode='http://schemas.microsoft.com/office/drawing/2015/06/chart';
const filterUri='{02D57815-91ED-43CB-92C2-25804820EDAC}';
const display='http://schemas.microsoft.com/office/drawing/2017/03/chart';
const displayUri='{56B9EC1D-385E-4148-901F-78D8002777C0}';
const flags=new Set(['bubble3D','invertIfNegative']);
const children=(p?:Element)=>p?.children.filter((n):n is Element=>n.kind==='element')??[];
const named=(p:Element|undefined,ns:string,key:string)=>children(p).filter(n=>n.name.namespaceUri===ns&&n.name.localName===key);
const single=(p:Element|undefined,ns:string,key:string)=>{
  const found=named(p,ns,key);
  return found.length===1?found[0]:undefined;
};
const text=(n?:Element)=>n?.children.map(c=>c.kind==='text'?c.value:'').join('');
const value=(n?:Element)=>n&&getOoxmlAttribute(n,'','val');
const uint=(v?:string)=>v!==undefined&&/^\d{1,10}$/u.test(v)&&Number(v)<=0xffffffff?Number(v):undefined;
const guid=(v?:string)=>v&&/^\{[\da-f]{8}-(?:[\da-f]{4}-){3}[\da-f]{12}\}$/iu.test(v)?v.toUpperCase():undefined;
const digest=(v:unknown)=>sha256Hex(Buffer.from(JSON.stringify(v)));
const drop=(p:Element,n:Element)=>{
  const at=p.children.indexOf(n);
  if(at<0)throw new Error('Chart extension no longer belongs to the selected node');
  p.children.splice(at,1);
};
const keyName=(node:Element)=>node.name.localName;

// A source edit retains only overrides whose original worksheet cell is
// still present. Moving a label also moves its rich text and local extensions.
export function moveChartPointOverrides(series: Element, before: string, after: string) {
  const ns = series.name.namespaceUri;
  const from = sheetRange(before), to = sheetRange(after);
  if (!from?.sheet || !to?.sheet) throw new Error('Chart tracking requires local cell ranges');
  const sameSheet = from.sheet.toLowerCase() === to.sheet.toLowerCase();
  const move = (parent: Element, name: string) => {
    const used = new Set<number>();
    for (const point of named(parent, ns, name)) {
      const node = single(point, ns, 'idx');
      const raw = value(node)?.trim();
      const index = raw && /^\+?\d+$/u.test(raw) ? Number(raw) : -1;
      if (!node || used.has(index) || !sheetSeriesCell(from, index))
        throw new Error('Chart point index is ambiguous or outside its source range');
      used.add(index);
      const row = from.start.row + (from.start.row === from.end.row ? 0 : index);
      const column = from.start.column + (from.start.column === from.end.column ? 0 : index);
      if (!sameSheet || row < to.start.row || row > to.end.row || column < to.start.column || column > to.end.column) {
        drop(parent, point);
      } else {
        const next = row - to.start.row + column - to.start.column;
        if (index !== next) setOoxmlAttribute(node, ooxmlName('', 'val', ''), String(next));
      }
    }
  };
  move(series, 'dPt');
  for (const labels of named(series, ns, 'dLbls')) move(labels, 'dLbl');
}

type Index={index:number;uid:string};
export type ValueLookup=(sheet:string,row:number,col:number)=>unknown;
type Response={restore?:(get:ValueLookup)=>void;slot:{name:string;key:string;host:string;signature:string;value?:string;index?:number;uid?:string;cell?:string;
  source?:'2012'|'2014';format?:'element'|'attribute';decoded?:string};remove:()=>void};

function mapOf(list:Element,chart:string) {
  const entries=new Map<string,{entry:Element;map:Element;binding:Index}>();
  const used=new Set<number>();
  for (const ext of named(list,chart,'ext')) {
    if(getOoxmlAttribute(ext,'','uri')?.toUpperCase()!==filterUri)continue;
    const map=single(ext,c16,'datapointuniqueidmap');
    if(!map||children(ext).length!==1)continue;
    for(const entry of named(map,c16,'ptentry')){
      const index=uint(text(single(entry,c16,'ptidx'))),uid=guid(value(single(entry,c16,'uniqueID')));
      if(index===undefined||!uid||used.has(index)||entries.has(uid))return;
      entries.set(uid,{entry,map,binding:{index,uid}});
      used.add(index);
    }
  }
  return entries;
}

function property(node:Element,chart:string,point?:number):string|undefined {
  const name=keyName(node);
  if(flags.has(name)){
    const raw=value(node)??'1';
    return ['0','1','true','false'].includes(raw)?raw:undefined;
  }
  if(name==='explosion'){
    const amount=uint(value(node));
    return amount===undefined?undefined:String(amount);
  }
  if(name==='marker'){
    const symbol=value(single(node,chart,'symbol')),size=uint(value(single(node,chart,'size')));
    return symbol ? symbol+(size!==undefined?'/'+size:'') : undefined;
  }
  if(name==='dLbl'){
    const index=uint(value(single(node,chart,'idx')));
    return index===undefined||point!==undefined&&point!==index?undefined:String(index);
  }
  if(name==='spPr') {
    const ns=chart===OOXML_NAMESPACE.strictChart?OOXML_NAMESPACE.strictDrawingml:OOXML_NAMESPACE.drawingml;
    const color=children(single(node,ns,'solidFill')).find(n=>n.name.namespaceUri===ns&&['srgbClr','schemeClr'].includes(keyName(n)));
    return value(color)??children(node).filter(n=>n.name.namespaceUri===ns).map(keyName).join(',');
  }
  return undefined;
}

// The two editions use different identities. The 2012 exception targets a
// sheet cell. The 2014 exception uses the GUID-to-index map of this series
// only. Never bind a GUID using a different series or list position.
export function pointExtensions(series:Element,key:string,chart:string):Response[]{
  const list=single(series,chart,'extLst');
  if(!list)return [];
  const map=mapOf(list,chart);
  const result:Response[]=[];
  const used=new Set<string>();
  for(const ext of named(list,chart,'ext')){
    if(getOoxmlAttribute(ext,'','uri')?.toUpperCase()!==filterUri||children(ext).length!==1)continue;
    const group=itemAt(children(ext), 0),ns=group.name.namespaceUri;
    if(![c15,c16].includes(ns)||keyName(group)!=='categoryFilterExceptions')continue;
    const source=ns===c15?'2012':'2014';
    const entries=named(group,ns,'categoryFilterException');
    if(!entries.length||children(group).length!==entries.length)continue;
    for(const entry of entries){
      const cell=ns===c15?text(single(entry,ns,'sqref')):undefined;
      const uid=ns===c16?guid(value(single(entry,ns,'uniqueId'))):undefined;
      if(uid)used.add(uid);
      const reference=uid?map?.get(uid):undefined;
      if(ns===c16&&!reference)continue;
      if(ns===c15&&(!cell||! /^(?:'(?:[^']|'')+'|[^'!\s]+)!\$[A-Z]{1,3}\$[1-9]\d{0,6}$/iu.test(cell)))continue;
      if (!cell && !reference) continue;
        const target=cell?{cell}:reference?.binding;
      const path=key+'/categoryFilterExceptions@'+source+'/'+(cell??uid);
      const signature=digest([entry,reference?.entry]);
      const host='categoryFilterException';
      result.push({slot:{host:'ser',name:'categoryFilterExceptions',key:path,signature,source,...target},
        restore:get=>restorePoint(series,entry,cell,reference?.binding.index,get),
        remove:()=>{
          drop(group,entry);
          if(!children(group).length)drop(list,ext);
          if(!children(list).length)drop(series,list);
        }});
      for(const node of children(entry)){
        if(node.name.namespaceUri!==ns)continue;
        const name=keyName(node),val=property(node,chart,reference?.binding.index);
        if(val===undefined)continue;
        result.push({slot:{name,key:path+'/'+name,host,signature,source,...target,value:val.slice(0,256)},
          remove:()=>drop(entry,node)});
      }
    }
  }
  for(const [uid,{entry,map:owner,binding}] of map??[]){
    result.push({slot:{name:'datapointuniqueidmap',key:key+'/datapointuniqueidmap/'+uid,host:'ser',signature:digest(entry),...binding},
      remove:()=>{
        if(used.has(uid))throw new Error('Remove the dependent chart point exception before removing its identity');
        drop(owner,entry);
      }});
  }
  return result;
}

export function formatExtensions(node:Element,key:string):Response[]{
  const host=keyName(node);
  const result:Response[]=[];
  function add(format:'attribute'|'element',raw:string,signature:string,remove:()=>void){
    // Decode each original escape exactly once, including an escaped underscore.
    const decoded=raw.replace(/_x([\da-f]{4})_/giu,(_,digits:string)=>String.fromCharCode(parseInt(digits,16)));
    result.push({slot:{name:'formatcode2',key:key+'/'+(format==='attribute'?'@':'')+'formatcode2',host,signature,
      format,value:raw.slice(0,256),decoded:decoded.slice(0,256)},remove});
  }
  if(host==='numFmt'){
    const attribute=node.attributes.find(a=>a.name.namespaceUri===numericCode&&a.name.localName==='formatcode2');
    if(attribute)add('attribute',attribute.value,digest(attribute),()=>node.attributes.splice(node.attributes.indexOf(attribute),1));
  }
  if(host==='numCache'||host==='numLit'){
    const field=single(node,numericCode,'formatcode2');
    if(field&&!children(field).length)add('element',text(field)??'',digest(field),()=>drop(node,field));
  }
  return result;
}

export function chartDisplayOption(chart:Element,key:string):Response[] {
  const ns=chart.name.namespaceUri,list=single(chart,ns,'extLst');
  if(!list)return [];
  const result:Response[]=[];
  for(const ext of named(list,ns,'ext')){
    if(getOoxmlAttribute(ext,'','uri')?.toUpperCase()!==displayUri||children(ext).length!==1)continue;
    const options=single(ext,display,'dataDisplayOptions16');
    if(!options)continue;
    const field=single(options,display,'dispNaAsBlank'),flag=value(field)??'0';
    if(!['0','1','false','true'].includes(flag))continue;
    result.push({slot:{host:'chart',name:'dataDisplayOptions16',key:key+'/dataDisplayOptions16',signature:digest(options),
      value:'dispNaAsBlank='+flag},remove:()=>{
        drop(list,ext);if(!children(list).length)drop(chart,list);
      }});
  }
  return result;
}

// Resolve only through the authorized, staged chart workbook. A point that
// cannot be resolved there is not a zero or a blank.
function restorePoint(series:Element,entry:Element,cell:string|undefined,mapped:number|undefined,get:ValueLookup) {
  const {namespaceUri:ns,prefix}=series.name;
  const make=(key:string,attributes:Record<string,string>={},nodes:Element['children']=[]):Element=>({
    kind:'element',name:ooxmlName(prefix,key,ns),children:nodes,
    attributes:Object.entries(attributes).map(([key,value])=>({name:ooxmlName('',key,''),value})),
  });
  const one=(owner:Element,key:string)=>{
    const field=single(owner,ns,key);
    if(!field)throw new Error('Missing or ambiguous chart reference '+key);
    return field;
  };
  function source(key:string,kind:'num'|'str'){
    const ref=one(one(series,key),kind+'Ref'),cache=one(ref,kind+'Cache');
    const range=sheetRange(text(one(ref,'f'))??''),count=uint(value(one(cache,'ptCount')));
    if(!range?.sheet||!count||count>100000)throw new Error('Expected a bounded embedded chart reference');
    const rows=range.end.row-range.start.row,cols=range.end.column-range.start.column;
    if(rows&&cols||rows+cols+1!==count)throw new Error('Inconsistent chart reference and cache');
    return {cache,count,start:range.start,sheet:range.sheet,step:rows>0,kind};
  }
  const values=source('val','num'),labels=source('cat','str');
  const coordinate=cell&&sheetRange(cell);
  const offset=coordinate&&coordinate.sheet?.toLowerCase()===values.sheet.toLowerCase()?
    values.step?coordinate.start.row-values.start.row:coordinate.start.column-values.start.column:undefined;
  const candidate=mapped??offset;
  if(candidate===undefined||candidate<0||candidate>=values.count||labels.count!==values.count||
    coordinate&&(values.step?coordinate.start.column!==values.start.column:coordinate.start.row!==values.start.row))
    throw new Error('Chart exception is outside the selected series');
  const index=candidate;
  const indexText=String(index);
  function prepare({cache,start,step,sheet,kind,count}:ReturnType<typeof source>){
    const raw=get(sheet,start.row+(step?index:0),start.column+(step?0:index));
    if(kind==='num'?typeof raw!=='number'||!Number.isFinite(raw):typeof raw!=='string')
      throw new Error('Source cell has no compatible cached value');
    const expected=String(raw);
    let previous=-1,exists=false;
    let before=single(cache,ns,'extLst');
    for(const point of named(cache,ns,'pt')){
      const pos=uint(getOoxmlAttribute(point,'','idx'));
      if(pos===undefined||pos<=previous||pos>=count)throw new Error('Chart cache indexes are not unique and ordered');
      if(pos===index){
        exists=true;
        const found=text(one(point,'v'));
        if(kind==='num'?Number(found)!==raw:found!==expected)throw new Error('Existing point differs from workbook');
      }
      if(previous<index&&pos>index)before=point;
      previous=pos;
    }
    if(exists)return;
    return ()=>cache.children.splice(before?cache.children.indexOf(before):cache.children.length,0,
      make('pt',{idx:indexText},[make('v',{},[{kind:'text',value:expected}])]));
  }
  const putValue=prepare(values),putLabel=prepare(labels);
  if(!putValue&&!putLabel)throw new Error('The selected chart data is already present');
  const data=new Map<string,Element>();
  for(const prop of children(entry)){
    const key=keyName(prop);
    if(prop.name.namespaceUri!==entry.name.namespaceUri||data.has(key))
      throw new Error('Unrecognized or duplicate chart exception property');
    if(key==='uniqueId'||key==='sqref')continue;
    if(property(prop,ns,index)===undefined)throw new Error('Invalid chart exception property');
    data.set(key,{...prop,name:ooxmlName(prefix,key,ns)});
  }
  const label=data.get('dLbl');
  const props=['invertIfNegative','marker','bubble3D','explosion','spPr'].map(k=>data.get(k)).filter(node => node !== undefined);
  const next=(owner:Element,before:string[],node:Element)=>{
    const index=owner.children.findIndex(n=>n.kind==='element'&&n.name.namespaceUri===ns&&before.includes(keyName(n)));
    owner.children.splice(index<0?owner.children.length:index,0,node);
  };
  if(props.length){
    if(named(series,ns,'dPt').some(p=>uint(value(single(p,ns,'idx')))===index))
      throw new Error('The target data point already has formatting');
    next(series,['dLbls','trendline','errBars','cat','val','shape','smooth','extLst'],
      make('dPt',{},[make('idx',{val:indexText}),...props]));
  }
  if(label){
    const existing=named(series,ns,'dLbls');
    const owner=existing[0]??make('dLbls');
    if(existing.length>1||named(owner,ns,'dLbl').some(p=>uint(value(single(p,ns,'idx')))===index))
      throw new Error('The target point already has a label');
    if(!existing.length)next(series,['trendline','errBars','cat','val','shape','smooth','extLst'],owner);
    const at=owner.children.findIndex(n=>n.kind==='element'&&n.name.namespaceUri===ns&&keyName(n)!=='dLbl');
    owner.children.splice(at<0?owner.children.length:at,0,label);
  }
  putValue?.();putLabel?.();
}

const ac='http://schemas.microsoft.com/office/drawing/2014/chart/ac';
// Accept a single known choice with an independently readable classic
// literal. Mixed or unresolved markup keeps the legacy projection.
export function categoryAlternative(host?:Element) {
  if(!host||host.name.localName!=='cat')return;
  const token=OOXML_NAMESPACE.markupCompatibility,ns=host.name.namespaceUri;
  if(children(host).length!==1)return;
  const container=single(host,token,'AlternateContent');
  const choice=single(container,token,'Choice'),old=single(container,token,'Fallback');
  const data=single(choice,ac,'multiLvlStrLit'),fallback=single(old,ns,'strLit');
  if(!container||!choice||!old||!data||!fallback||children(container).length!==2||children(container)[0]!==choice||
      children(choice).length!==1||children(old).length!==1||!data.name.prefix||
      data.name.prefix!==getOoxmlAttribute(choice,'','Requires')?.trim())return;
  if([container,choice,old].some(n=>n.attributes.some(a=>a.name.namespaceUri!==OOXML_NAMESPACE.xmlns &&
      !(n===choice&&!a.name.namespaceUri&&a.name.localName==='Requires'))))return;
  const count=uint(value(single(data,ns,'ptCount'))),levels=named(data,ns,'lvl');
  if(!count||count>100000||count!==uint(value(single(fallback,ns,'ptCount')))||!levels.length)return;
  for(const group of [fallback,...levels]){
    const seen=new Set<number>();
    for(const item of named(group,ns,'pt')){
      const i=uint(getOoxmlAttribute(item,'','idx'));
      if(i===undefined||i>=count||seen.has(i)||!single(item,ns,'v'))return;
      seen.add(i);
    }
  }
  return {container,data,fallback,old,levels:levels.length};
}
export function categorySlot(host:Element,key:string):Response[] {
  const alternative=categoryAlternative(host);
  if(!alternative)return [];
  const {container,fallback,old,levels}=alternative;
  return [{slot:{name:'multiLvlStrLit',key:key+'/multiLvlStrLit',host:'cat',value:String(levels),signature:digest(container)},
    remove:()=>{
      for(const parent of [old,container])for(const attr of parent.attributes){
        if(attr.name.namespaceUri===OOXML_NAMESPACE.xmlns &&
           !fallback.attributes.some(a=>a.name.qualifiedName===attr.name.qualifiedName))fallback.attributes.push(attr);
      }
      host.children.splice(host.children.indexOf(container),1,fallback);
    }}];
}
