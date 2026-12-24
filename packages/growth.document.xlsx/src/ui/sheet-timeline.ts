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
import { element, field, textButton } from '@mokrew/workbench/ui/elements';
import { object, stringValue } from '@mokrew/contracts/field-values';

type Fields=Record<string,unknown>;

export function paintSheetTimeline(source:Fields,local:(zh:string,en:string)=>string,
    apply?:(start:string,end:string)=>void):HTMLElement {
  const box=element('section','worksheet-timeline');
  const title=stringValue(source.caption)||stringValue(source.field)||stringValue(source.name);
  box.setAttribute('aria-label',title);
  if(source.showHeader!==false)box.append(element('strong','worksheet-timeline-caption',title));
  const dates=object(source.bounds);
  const memo=object(source.selection);
  const min=stringValue(dates.start).slice(0,10);
  const max=stringValue(dates.end).slice(0,10);
  const savedStart=stringValue(memo.start).slice(0,10)||min;
  const savedEnd=stringValue(memo.end).slice(0,10)||max;
  const range=element('div','worksheet-timeline-range');
  range.setAttribute('role','status');
  range.textContent=savedStart+' — '+savedEnd;
  range.setAttribute('aria-label',local('已选日期范围','Selected date range'));
  box.append(range);
  const track=element('div','worksheet-timeline-track');
  track.setAttribute('aria-hidden','true');
  const start=Date.parse(min),end=Date.parse(max),span=Math.max(1,end-start);
  const startPercent=(Date.parse(savedStart)-start)/span*100;
  const endPercent=(Date.parse(savedEnd)-start)/span*100;
  if(Number.isFinite(startPercent)&&Number.isFinite(endPercent)){
    track.style.setProperty('--timeline-start',Math.max(0,Math.min(100,startPercent))+'%');
    track.style.setProperty('--timeline-end',Math.max(0,Math.min(100,endPercent))+'%');
  }
  box.append(track);
  if(!apply)return box;
  const date=(name:string,value:string)=>{
    const input=element('input');
    input.type='date';
    input.value=value;
    input.min=min;
    input.max=max;
    input.setAttribute('aria-label',name);
    return {input,field:field(name,input)};
  };
  const first=date(local('起始日期','Start date'),savedStart);
  const last=date(local('截止日期','End date'),savedEnd);
  const controls=element('div','worksheet-timeline-controls');
  const update=textButton(local('应用日期范围','Apply date range'),()=>apply(first.input.value,last.input.value),'check');
  const validate=()=>{update.disabled=!first.input.value||!last.input.value||!first.input.validity.valid
    ||!last.input.validity.valid||first.input.value>last.input.value};
  for(const control of [first.input,last.input])control.addEventListener('change',validate);
  const clear=textButton(local('清除日期筛选','Clear date filter'),()=>apply(min,max),'filter-x');
  clear.disabled=!memo.start&&!memo.end;
  controls.append(first.field,last.field,update,clear);
  box.append(controls);
  validate();
  return box;
}
