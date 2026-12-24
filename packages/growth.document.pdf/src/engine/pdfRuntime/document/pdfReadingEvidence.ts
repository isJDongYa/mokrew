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
import type { PdfPageOperationSnapshot as Op, PdfLogicalStructureSnapshot as Structure } from '../pdfTypes.js';

type Item={text:string;contentSource?:{start?:number;streamReference?:number[];operatorIndex?:number}};
type Issue={code:string;mcid:number;stream?:string;operators?:number[];owners?:string[];parent?:string|null};

// Page MCIDs are local to the page even if its /Contents is an array.
// A nested Form has its own namespace and must not satisfy a page reference.
export function verifyReadingTags(pageRef:string|undefined,parentKey:unknown,structure:Structure|undefined,ops:Op[]) {
  const issues:Issue[]=[];
  const identifiers=new Map<number,{indices:number[];stream:string}>();
  const elements=new Map<number,{id:string;ref?:string}[]>();
  const add=(issue:Issue)=>{if(issues.length<64)issues.push(issue)};
  for(const [i,op] of ops.entries()){
    const id=op.markedContent?.properties?.MCID;
    if(op.operator!=='BDC'||typeof id!=='number'||!Number.isSafeInteger(id)||op.scope?.resources?.length)continue;
    const stream=op.scope?.contentReference?.join(':')??'';
    const record=identifiers.get(id)??{indices:[],stream};
    if(record.indices.length<8)record.indices.push(i);
    identifiers.set(id,record);
  }
  if(!identifiers.size&&!structure?.elements?.length)return issues;
  for(const node of structure?.elements??[]) for(const kid of node.kids) {
    if(!("mcid" in kid)||kid.pageRef!==pageRef||kid.streamRef||kid.mcid===undefined)continue;
    const owners=elements.get(kid.mcid)??[];
    if(owners.length<8)owners.push(node);
    elements.set(kid.mcid,owners);
  }
  const mapping=structure?.parentTree?.entries.filter(entry=>entry.key===parentKey)??[];
  for(const [id,record] of identifiers) {
    const owners=elements.get(id)??[];
    const detail={mcid:id,operators:record.indices,stream:record.stream,owners:owners.map(o=>o.id)};
    if(record.indices.length>1)add({code:'duplicate-mcid',...detail});
    if(!owners.length)add({code:'missing-owner',...detail});
    if(owners.length>1)add({code:'multiple-owners',...detail});
    const parent=(mapping[0]?.slots??mapping[0]?.elementRefs)?.[id];
    if(!parent || mapping.length>1)add({code:mapping.length>1?'duplicate-parent':'missing-parent',...detail});
    else if(owners.length && !owners.some(o=>o.ref===parent))add({code:'parent-mismatch',parent,...detail});
  }
  for(const [id,owners] of elements) if(!identifiers.has(id))
    add({code:'unpainted-mcid',mcid:id,owners:owners.map(o=>o.id)});
  return issues;
}

// A private DP marker records actual whitespace omitted at wrapping in a
// native BT/ET. Treat it as evidence only if every show operation maps once.
type ParagraphRow=[number,number,number,number,number,'left'|'center'|'right'|'justify'];
export interface TextLayoutBreak {
  group:string;
  index:number;
  before:string;
  after?:string;
  params?:ReturnType<typeof paragraphParameters>;
}

function paragraphParameters(props:NonNullable<Op['markedContent']>['properties'],gaps:string[]) {
  const rows=props?.Paragraphs,width=props?.Width;
  if (!Array.isArray(rows)||rows.length!==gaps.join('').split('\n').length||
      typeof width!=='number'||!Number.isFinite(width)||width<1||width>14400)return;
  if(!rows.every((row):row is ParagraphRow=>Array.isArray(row)&&row.length===6 && row.slice(0,5).every(x=>typeof x==='number'&&Number.isFinite(x)&&x>=0&&x<=14400)
      && typeof row[0]==='number' && row[0]<width && typeof row[1]==='number' && row[1]<width
      && typeof row[4]==='number' && row[4]>=1 && row[4]<=720 && typeof row[5]==='string' && ['left','center','right','justify'].includes(row[5])))return;
  return rows.map(([indent,hanging,before,after,lineHeight,align])=>({width,indent,hanging,before,after,lineHeight,align,source:'explicit'}));
}

export function assignedBreaks<T extends Item>(source:T[],ops:Op[]) {
  if (!ops.some(op=>op.operator==='DP' && op.markedContent?.tag==='MokrewTextGeometry'))return source;
  const index=new Map<string,number[]>();
  const key=(stream?:number[],start?:number)=>stream?.join(':')+'/'+start;
  for (const [i,item] of source.entries()) {
    const origin=item.contentSource;
    if(!origin?.streamReference || origin.operatorIndex===undefined)continue;
    const slot=key(origin.streamReference,origin.operatorIndex);
    const matches=index.get(slot)??[];
    matches.push(i);
    index.set(slot,matches);
  }
  const output=source.slice();
  let active:{group:string;gaps:string[];members:number[][];params:ReturnType<typeof paragraphParameters>}|undefined;
  // New AST nodes have no byte span until compilation. Address them by
  // stream and operator, which distinguishes all unsaved show operations.
  const counters=new Map<string,number>();
  for (const op of ops) {
    if(op.scope?.resources?.length)continue;
    const stream=op.scope?.contentReference?.join(':')??'';
    const ordinal=counters.get(stream)??0;
    counters.set(stream,ordinal+1);
    if (op.operator==='BT')active=undefined;
    if (op.operator==='DP' && op.markedContent?.tag==='MokrewTextGeometry') {
      const gaps=op.markedContent.properties?.Gaps;
      active=Array.isArray(gaps)&&gaps.length>=2&&gaps.length<=4001&&gaps.every((g):g is string=>typeof g==='string'&&/^[ \n]*$/u.test(g))&&gaps.join('').length<=4000
        ?{group:key(op.scope?.contentReference,ordinal),gaps,members:[],params:paragraphParameters(op.markedContent.properties,gaps)}:undefined;
    }
    if(!active)continue;
    if(op.operator==='Tj'||op.operator==='TJ'){
      const found=index.get(key(op.scope?.contentReference,ordinal));
      if(!found || !found.length || found.length!==1 && (!active.params||op.operator!=='TJ'))active=undefined;
      else active.members.push(found);
    } else if(op.operator==='ET') {
      const {group,gaps,members,params}=active;
      let index=0;
      if(members.length+1===gaps.length) members.forEach((row,n)=>row.forEach((i,j)=>{
        const last=n===members.length-1 && j===row.length-1;
        output[i]={...itemAt(source,i),layoutBreak:{group,index,before:j?'':itemAt(gaps, n),after:last?gaps[n+1]:undefined,
          ...(params && index===0?{params}:{})}};
        index++;
      }));
      active=undefined;
    }
  }
  return output;
}
