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
import { optionalField } from '@mokrew/contracts/field-values';
import { isList } from '../spreadsheet/array.js';
import type { PivotValue as Member } from '../spreadsheet/gridEdits.js';
import type { PivotGroupSettings as Group, PivotGrouping } from '../spreadsheet/pivotPlans.js';
import { requirePivot } from '../spreadsheet/pivotPlans.js';

const key=(member:Member|undefined)=>member&&(member.kind==='text'||member.kind==='number')?String(member.value):undefined;
export function planMemberGroup(settings:Group,records:Member[][]):PivotGrouping{
  const {field,unit}=settings;
  const raw=records.map(row=>row[field]);
  if(raw.length===0||raw.some(item=>!item||!['text','number'].includes(item.kind)))throw Error('选区包含空白或不支持的分组值。');
  const lookup=new Map<string,string>();
  const labels:string[]=[];
  let start:number|undefined,end:number|undefined;
  if(unit==='range'){
    if(raw.some(v=>v?.kind!=='number'))throw Error('该字段包含非数值。');
    const numbers=raw.map(v=>Number(key(v))),interval=Number(settings.interval);
    start=settings.start??Math.min(...numbers);
    end=settings.end??Math.max(...numbers);
    if(!(interval>0&&Number.isFinite(interval))||end<start||!Number.isFinite(start+end)||(end-start)/interval>999)
      throw Error('请输入有效步长，最多支持 1000 个数值组。');
    for(let i=0;i<=Math.floor((end-start)/interval);i++){
      const low=start+i*interval;
      labels.push(String(Number(low.toPrecision(12)))+' – '+Number((low+interval).toPrecision(12)));
    }
    for(const n of numbers){
      const index=Math.floor((n-start)/interval);
      if(index<0||!labels[index])throw Error('新值超出分组边界，请先取消分组。');
      lookup.set(String(n),requirePivot(labels[index]));
    }
  }else{
    const name=settings.name?.trim(),members=settings.members;
    if(!name||name.length>80||!isList(members)||new Set(members).size<2)throw Error('请选择至少两个不同的行标签并输入组名。');
    const values=new Set(raw.map(m=>requirePivot(key(m))));
    if(values.has(name)||members.some(m=>!values.has(m)))throw Error('组名重复或分组项不存在。');
    for(const key of values){
      const shown=members.includes(key)?name:key;
      lookup.set(key,shown);
      if(!labels.includes(shown))labels.push(shown);
    }
  }
  const label=(m:Member):Extract<Member,{kind:'text'}>=>({kind:'text',value:requirePivot(lookup.get(requirePivot(key(m))))});
  return {...settings,...optionalField('start', start),...optionalField('end', end),labels,label,position:(m:Member)=>labels.indexOf(requirePivot(key(m)))};
}
