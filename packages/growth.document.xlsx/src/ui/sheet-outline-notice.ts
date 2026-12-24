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
import { itemAt, isList, isObject } from '@mokrew/contracts/field-values';
import {sheetColumn, type SheetLayout} from '@mokrew/document/sheet-layout';
import { button, element, icon } from '@mokrew/workbench/ui/elements';
import type {SheetOutlineGroup} from './sheet-outline.js';

type Axis = SheetOutlineGroup['axis'];
type Span = {first:number;last:number};
type Cause = 'manual'|'filter'|'both'|'unknown';
type Detail = Span & {axis:Axis;cause:Cause};
type Sheet = {
  id:string; layout?:SheetLayout; outlineGroups?:SheetOutlineGroup[];
  manualHiddenRows?:number[]; filteredHiddenRows?:number[]; unattributedHiddenRows?:number[];
};
type Command = Record<string,unknown>;
type Label = (zh:string,en:string)=>string;
export type OutlineChange = {
  id:string; action:string; level:number; before:Detail[]; areas:Record<Axis,Span[]>;
};

function merge(parts:Span[]) {
  const ranges:Span[]=[];
  for(const {first,last} of parts.sort((a,b)=>a.first-b.first)){
    const prior=ranges.at(-1);
    if(prior && first<=prior.last+1)prior.last=Math.max(prior.last,last);
    else ranges.push({first,last});
  }
  return ranges;
}

// Only direct outline gestures (including a simultaneous row/column operation) have
// this feedback. A subtotal or another editor transaction owns its own result.
export function outlineChange(sheet:Sheet|undefined,command:Command):OutlineChange|undefined {
  if(!sheet)return;
  const changes=command.kind==='document.batch'?command.commands:[command];
  if(!isList(changes)||!changes.length||changes.length>2||!changes.every(isObject)||
    !changes.every(c=>c.kind==='sheet.setOutline' && c.sheetId===sheet.id && c.action===itemAt(changes, 0).action))return;
  const hiding:Record<Axis,Span[]>={row:[],column:[]};
  const areas:Record<Axis,Span[]>={row:[],column:[]};
  const action=String(itemAt(changes, 0).action),level=Number(itemAt(changes, 0).level);
  for(const cmd of changes){
    const axis=cmd.axis;
    if(axis!=='row'&&axis!=='column')return;
    if(action==='clear'||action==='showLevel'){
      for(const g of sheet.outlineGroups??[])if(g.axis===axis && (action==='clear'||g.collapsed!==(g.level>=level)))
        (action==='showLevel'&&!g.collapsed?hiding:areas)[axis].push({first:g.first,last:g.last});
    }else (action==='collapse'?hiding:areas)[axis].push({first:Number(cmd.first),last:Number(cmd.last)});
  }
  return {id:sheet.id,action,level,before:hiddenDetails(sheet,hiding),areas};
}

// Use the visible side of the operation: before hiding details or after releasing
// them. The effective hidden bit inside a collapsed group alone is not evidence
// that the user manually hid a row. A still-collapsed child remains out of scope.
export function retainedOutlineDetails(change:OutlineChange,sheet:Sheet):Detail[] {
  if(change.id!==sheet.id)return [];
  return [...change.before,...hiddenDetails(sheet,change.areas)];
}

function hiddenDetails(source:Sheet,requested:Record<Axis,Span[]>):Detail[] {
  const details:Detail[]=[];
  for(const axis of ['row','column'] as const){
    const areas=merge(requested[axis]);
    if(!areas.length)continue;
    const covered=merge((source.outlineGroups??[]).filter(g=>g.axis===axis&&g.collapsed));
    let area=0,cover=0;
    const add=(first:number,last:number,cause:Cause)=>{
      const prior=details.at(-1);
      if(prior&&prior.axis===axis&&prior.cause===cause&&prior.last+1===first)prior.last=last;
      else details.push({axis,first,last,cause});
    };
    const include=(first:number,last:number,cause:Cause)=>{
      while(area<areas.length&&itemAt(areas, area).last<first)area++;
      for(let i=area;i<areas.length && itemAt(areas, i).first<=last;i++){
        let start=Math.max(first,itemAt(areas, i).first);
        const end=Math.min(last,itemAt(areas, i).last);
        while(cover<covered.length&&itemAt(covered, cover).last<start)cover++;
        for(let k=cover;k<covered.length && itemAt(covered, k).first<=end;k++){
          if(start<itemAt(covered, k).first)add(start,itemAt(covered, k).first-1,cause);
          start=itemAt(covered, k).last+1;
        }
        if(start<=end)add(start,end,cause);
      }
    };
    if(axis==='column'){
      for(const c of (source.layout?.columns??[]).filter(c=>c.hidden).sort((a,b)=>a.min-b.min))
        include(c.min,c.max,'manual');
    }else{
      const manual=new Set(source.manualHiddenRows),filtered=new Set(source.filteredHiddenRows);
      const unknown=new Set(source.unattributedHiddenRows);
      for(const {row} of (source.layout?.rows??[]).filter(r=>r.hidden).sort((a,b)=>a.row-b.row)){
        const cause=unknown.has(row)?'unknown':filtered.has(row)?manual.has(row)?'both':'filter':'manual';
        include(row,row,cause);
      }
    }
  }
  return details;
}

export function showOutlineNotice(grid:HTMLElement,change:OutlineChange,sheet:Sheet,t:Label,
    neighbor:(detail:Detail)=>string|undefined,jump:(cell:string)=>void,signal:AbortSignal) {
  const entries=retainedOutlineDetails(change,sheet);
  if(!entries.length||signal.aborted||grid.hidden)return;
  const status=element('aside','worksheet-outline-notice');
  status.setAttribute('aria-label',t('分级显示说明','Outline visibility'));
  status.dataset.action=change.action;
  const title=change.action==='showLevel'?t('已显示级别 ','Showing level ')+change.level:
    change.action==='expand'?t('已展开','Expanded'):change.action==='collapse'?t('已折叠','Collapsed'):
    change.action==='clear'?t('已清除分级显示','Outline cleared'):change.action==='group'?t('已创建组','Grouped'):t('已取消组合','Ungrouped');
  const reason=(cause:Cause)=>cause==='manual'?t('手动隐藏','Manually hidden'):
    cause==='filter'?t('筛选隐藏','Filtered out'):cause==='both'?t('手动和筛选同时隐藏','Manually hidden and filtered'):
    t('原有隐藏，来源不明','Existing hidden state, origin unknown');
  const label=({axis,first,last,cause}:Detail)=>{
    const number=(n:number)=>axis==='row'?String(n):sheetColumn(n);
    const span=number(first)+(first===last?'':'–'+number(last));
    return (axis==='row'?t('第 '+span+' 行','Row '+span):t(span+' 列','Column '+span))+' · '+reason(cause);
  };
  const line=element('div','worksheet-outline-message');
  const message=element('div');
  message.setAttribute('role','status');
  message.setAttribute('aria-atomic','true');
  const count=entries.length>2?t(' 等 '+entries.length+' 段',' ('+entries.length+' ranges)'):'';
  message.append(element('strong','',title+t('，已保留隐藏状态',' · Hidden settings retained')),element('span','',entries.slice(0,2).map(label).join(t('，',', '))+count));
  const details=element('div','worksheet-outline-details');
  details.hidden=true;
  let timer:number;
  const dismiss=()=>{
    clearTimeout(timer);
    status.remove();
    signal.removeEventListener('abort',dismiss);
  };
  const schedule=()=>{
    clearTimeout(timer);
    if(details.hidden&&!status.matches(':hover,:focus-within'))timer=window.setTimeout(dismiss,10000);
  };
  const close=()=>{dismiss();jump('')};
  const more=button(t('查看明细','Details'),()=>{
    details.hidden=!details.hidden;
    more.setAttribute('aria-expanded',String(!details.hidden));
    more.textContent=details.hidden?t('查看明细','Details'):t('收起明细','Hide details');
    more.setAttribute('aria-label',more.textContent);
    if(!details.hidden&&!details.childElementCount){
      details.append(element('p','',t('展开和清除分级只恢复被组折叠的明细。其他隐藏状态保持不变。',
        'Expanding or clearing an outline reveals only grouped details. Other hidden rows and columns remain hidden.')));
      if(entries.some(d=>d.cause==='unknown'))details.append(element('p','',t('原表未区分筛选与手动隐藏，已保留原状。',
        'The workbook does not distinguish filtering from manual hiding. Existing visibility was preserved.')));
      let offset=0;
      const next=button(t('显示更多','Show more'),()=>append(),undefined,'text-button');
      const append=()=>{
        for(const item of entries.slice(offset,offset+30)){
          const row=element('div');
          row.dataset.cause=item.cause;
          row.append(element('span','',label(item)));
          const cell=neighbor(item);
          if(cell)row.append(button(t('定位到 ','Go to ')+cell,()=>{dismiss();jump(cell)},undefined,'text-button'));
          details.append(row);
        }
        offset+=30;
        if(offset<entries.length)details.append(next);
        else next.remove();
      };
      append();
    }
    schedule();
  },undefined,'text-button');
  more.setAttribute('aria-expanded','false');
  line.append(icon('info'),message,more,button(t('关闭说明','Dismiss'),close,'x'));
  status.append(line,details);
  status.addEventListener('pointerdown',event=>event.stopPropagation());
  status.addEventListener('keydown',event=>{
    event.stopPropagation();
    if(event.key==='Escape'){event.preventDefault();close()}
  });
  status.addEventListener('pointerenter',()=>clearTimeout(timer));
  status.addEventListener('pointerleave',schedule);
  status.addEventListener('focusin',()=>clearTimeout(timer));
  status.addEventListener('focusout',schedule);
  signal.addEventListener('abort',dismiss,{once:true});
  grid.append(status);
  schedule();
  return dismiss;
}
