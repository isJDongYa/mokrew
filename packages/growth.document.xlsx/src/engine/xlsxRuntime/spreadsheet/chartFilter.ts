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
import {isList} from './array.js';
import type { OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { sheetRange } from '@mokrew/document/sheet-layout';
import { childOoxmlElements,firstOoxmlElement,findOoxmlElements,getOoxmlAttribute,
  ooxmlElement,ooxmlName } from '@mokrew/document/opc/ooxml/xmlAst';

export const chart2012='http://schemas.microsoft.com/office/drawing/2012/chart';
const filterUri='{02D57815-91ED-43cb-92C2-25804820EDAC}';
const types={bar:'Bar',line:'Line',area:'Area',pie:'Pie',doughnut:'Pie',scatter:'Scatter',bubble:'Bubble',
  radar:'Radar',surface:'Surface',stock:'Line',ofPie:'Pie'};
const nameOf=(plot: OoxmlXmlElement)=>types[plot.name.localName.replace(/(?:3D)?Chart$/u,'') as keyof typeof types];
const child=(node: OoxmlXmlElement | undefined,name: string)=>node&&firstOoxmlElement(node,node.name.namespaceUri,name);
const text=(node: OoxmlXmlElement | undefined)=>node?.children.filter(c=>c.kind==='text'||c.kind==='cdata').map(c=>c.value).join('');
const attr=(name: string,value: string)=>({name:ooxmlName('',name,''),value:String(value)});
const extName=(n: OoxmlXmlElement)=>n.kind==='element'&&n.name.namespaceUri===chart2012;
// MS-ODRAWXML 2.2.1 binds each filter to a particular plot type.
// Another plot's wrapper or a future extension must remain untouched.
const filtered=(plot: OoxmlXmlElement)=>(n: OoxmlXmlElement)=>extName(n)&&!!nameOf(plot)&&n.name.localName==='filtered'+nameOf(plot)+'Series';
const references=(n: OoxmlXmlElement)=>extName(n)&&['fullRef','formulaRef'].includes(n.name.localName);
const val=(n: OoxmlXmlElement | undefined,k: string)=>Number(getOoxmlAttribute(child(n,k)??n,'','val'));
const extension=(owner: OoxmlXmlElement,create=false)=>{
  const ns=owner.name.namespaceUri,p=owner.name.prefix;
  let list=child(owner,'extLst');
  if(!list&&create)owner.children.push(list=ooxmlElement(ooxmlName(p,'extLst',ns)));
  if(!list)return [];
  let items=childOoxmlElements(list,ns,'ext').filter(n=>getOoxmlAttribute(n,'','uri')?.toUpperCase()===filterUri.toUpperCase());
  if(!items.length&&create){
    const ext=ooxmlElement(ooxmlName(p,'ext',ns),[attr('uri',filterUri)]);
    list.children.push(ext);
    items=[ext];
  }
  return items;
};

function remove(owner: OoxmlXmlElement,match: (node:OoxmlXmlElement)=>boolean){
  const list=child(owner,'extLst');
  if(!list)return;
  for(const ext of extension(owner)){
    if(!ext.children.some(n=>n.kind==='element'&&match(n)))continue;
    ext.children=ext.children.filter(n=>n.kind!=='element'||!match(n));
    if(!childOoxmlElements(ext).length)list.children.splice(list.children.indexOf(ext),1);
  }
  if(!childOoxmlElements(list).length)owner.children.splice(owner.children.indexOf(list),1);
}

export function clearNativeSeriesFilter(plot: OoxmlXmlElement){remove(plot,filtered(plot))}
export function appendFilteredSeries(plot: OoxmlXmlElement,series: OoxmlXmlNode,prefix: string){
  const kind=nameOf(plot);
  if(!kind)return;
  const wrapper=ooxmlElement(ooxmlName(prefix,'filtered'+kind+'Series',chart2012),[],[
    ooxmlElement(ooxmlName(prefix,'ser',chart2012),(series as OoxmlXmlElement).attributes,(series as OoxmlXmlElement).children),
  ]);
  const ext=itemAt(extension(plot,true), 0);
  ext.children.push(wrapper);
}

export function setFullReference(reference: OoxmlXmlElement | undefined,original: string,prefix: string){
  if(!reference||!original.includes('!'))return;
  const content=ooxmlElement(ooxmlName(prefix,'sqref',chart2012),[],[{kind:'text' as const,value:original}]);
  remove(reference,n=>extName(n)&&n.name.localName==='fullRef');
  itemAt(extension(reference,true), 0).children.push(ooxmlElement(ooxmlName(prefix,'fullRef',chart2012),[],[content]));
}

// Projection only for one-dimensional, same-sheet chart formula references.
// Commas in quoted sheet names must not be mistaken for union operators.
function excludedIndices(full: string,selected: string){
  if(full.length>8192||selected?.length>8192)return;
  const whole=sheetRange(full);
  if(!whole||!selected)return;
  const {start,end}=whole,down=start.column===end.column;
  const count=(down?end.row-start.row:end.column-start.column)+1;
  if(!down&&start.row!==end.row||count<1||count>10000)return;
  const input=selected.startsWith('(')&&selected.endsWith(')')?selected.slice(1,-1):selected;
  const pieces: string[]=[];
  let quoted=false,from=0;
  for(let i=0;i<input.length;i++){
    if(input[i]==="'")quoted=!quoted;
    if(input[i]===','&&!quoted){pieces.push(input.slice(from,i));from=i+1}
  }
  if(quoted)return;
  pieces.push(input.slice(from));
  const excluded=new Set(Array.from({length:count},(_,i)=>i));
  for(const value of pieces){
    const span=sheetRange(value.trim());
    if(!span||whole.sheet!==span.sheet||span.start.row<start.row||span.end.row>end.row||
      span.start.column<start.column||span.end.column>end.column)return;
    const from=down?span.start.row-start.row:span.start.column-start.column;
    const to=down?span.end.row-start.row:span.end.column-start.column;
    for(let i=from;i<=to;i++)excluded.delete(i);
  }
  return [...excluded];
}

// The editor keeps the full source in c15:fullRef and, for an excluded series,
// can omit c:f entirely in favour of c15:formulaRef. Normalize into the same
// logical series the editor uses, on a private parsed view or a writable draft.
export function importNativeChartFilter(area: OoxmlXmlElement){
  const ns=area.name.namespaceUri,p=area.name.prefix;
  const hiddenSeries: number[]=[];
  let hiddenCategories: number[] | undefined,unionHint: { full: string; excluded: number[]; points: string[]; }[] | undefined;
  for(const plot of childOoxmlElements(area,ns)){
    if(!nameOf(plot))continue;
    const visible=childOoxmlElements(plot,ns,'ser');
    const hidden=extension(plot).flatMap(ext=>childOoxmlElements(ext).filter(filtered(plot)))
      .map(wrapper=>child(wrapper,'ser')).filter(node=>node!==undefined);
    if(!visible.length)continue;
    for(const ser of hidden){
      ser.name=ooxmlName(p,'ser',ns);
      hiddenSeries.push(val(ser,'idx'));
    }
    const all=[...visible,...hidden];
    if(hidden.length){
      const at=plot.children.indexOf(itemAt(visible, 0));
      const series=new Set(visible);
      plot.children=plot.children.filter(n=>!series.has(n as OoxmlXmlElement));
      plot.children.splice(at,0,...all.sort((a,b)=>val(a,'order')-val(b,'order')));
      remove(plot,filtered(plot));
    }
    for(const ser of all){
      const ranges: { full: string; excluded: number[]; points: string[]; }[]=[];
      for(const type of ['numRef','strRef']){
        for(const ref of findOoxmlElements(ser,ns,type)){
          const meta=extension(ref).flatMap(ext=>childOoxmlElements(ext).filter(references));
          if(!meta.length)continue;
          const data=(k: string)=>text(child(meta.find(n=>(n).name.localName===k),'sqref'));
          const f=child(ref,'f'),full=data('fullRef'),selection=text(f)??data('formulaRef');
          const excluded=full&&selection?excludedIndices(full,selection):undefined;
          if(excluded?.length&&!hiddenCategories)hiddenCategories=excluded;
          // External sometimes rewrites the displayed areas as the union of
          // non-hidden rows, dropping a category exclusion. Only flag its
          // specific layout (extension before formula and compact cache).
          const extList=child(ref,'extLst');
          if(full&&excluded?.length&&selection?.startsWith('(')&&f&&extList&&ref.children.indexOf(extList)<ref.children.indexOf(f)){
            const cache=child(ref,type==='strRef'?'strCache':'numCache');
            const points=cache&&childOoxmlElements(cache,ns,'pt');
            if(points?.length&&points.length<=10000&&points.length===val(cache,'ptCount')&&
              points.every((pt,i)=>Number(getOoxmlAttribute(pt,'','idx'))===i))
              ranges.push({full,excluded,points:points.map(pt=>text(child(pt,'v'))??'')});
          }
          const target=excluded?full:selection;
          if(!target)continue;
          const node=f??ooxmlElement(ooxmlName(p,'f',ns));
          node.children=[{kind:'text' as const,value:target}];
          if(!f)ref.children.unshift(node);
          remove(ref,references);
        }
      }
      if(!unionHint&&ranges.length===2&&itemAt(ranges, 0).points.length===itemAt(ranges, 1).points.length&&
        itemAt(ranges, 0).excluded.join()===itemAt(ranges, 1).excluded.join())unionHint=ranges;
    }
  }
  return {hiddenSeries,hiddenCategories:hiddenCategories??[],...(unionHint?{unionHint}:{})};
}

// Resolve only a unique, ordered match of both value and label against the
// current sheet. A stale cache, duplicate pairs, or a genuine disjoint
// selection must never override a valid source range.
export function resolveChartExclusions(excluded: number[],hint: ReturnType<typeof importNativeChartFilter>['unionHint'],
    read: (formula:string) => unknown,visible: number[] | undefined){
  if(!hint||hint.length!==2||!isList(visible)||!excluded?.length)return excluded;
  const [a,b]=hint;
  if(!a||!b)return excluded;
  const left=read(a.full),right=read(b.full);
  if(!isList(left)||!isList(right)||left.length!==right.length||visible.length+excluded.length!==left.length||
    visible.length<=a.points.length||excluded.join()!==a.excluded.join())return excluded;
  const masked=new Set(excluded);
  const positions=new Map<string,number>();
  const key=(v:unknown,w:unknown)=>v==null||w==null?undefined:JSON.stringify([String(v),String(w)]);
  for(const i of visible){
    if(masked.has(i))return excluded;
    const id=key(left[i],right[i]);
    if(id!==undefined)positions.set(id,positions.has(id)?-1:i);
  }
  const keep=new Set<number>();
  let last=-1;
  for(let i=0;i<a.points.length;i++){
    const index=positions.get(key(a.points[i],b.points[i])??'');
    if(index===undefined||index<=last)return excluded;
    keep.add(index);
    last=index;
  }
  return visible.filter(i=>!keep.has(i));
}
