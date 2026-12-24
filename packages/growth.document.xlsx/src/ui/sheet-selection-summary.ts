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
import { isList } from '@mokrew/contracts/field-values';
import { cursor, element, type Anchor } from '@mokrew/workbench/ui/elements';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Values=Record<string,unknown>;
type Grouping='units'|'thousands'|'myriads'|'none';

const units=['','万','亿','兆','京'];

function formatValue(language:string,grouping:Grouping) {
  const grouped=new Intl.NumberFormat(language,{maximumSignificantDigits:14});
  const plain=new Intl.NumberFormat(language,{useGrouping:false,maximumSignificantDigits:10});
  const digits=new Intl.NumberFormat('en-US',{useGrouping:false,maximumSignificantDigits:14});
  return (value:number)=>{
    if(grouping==='none')return plain.format(value);
    if(grouping==='thousands')return grouped.format(value);
    const [whole,fraction]=digits.format(Math.abs(value)).split('.');
    const parts=(whole??'').match(/\d{1,4}(?=(?:\d{4})*$)/gu);
    if(!parts || parts.length>units.length)return grouped.format(value);
    const text=grouping==='myriads'?parts.join(' '):parts.map((part,i)=>
      part==='0000'&&(!fraction||i!==parts.length-1)?'':part+units[parts.length-1-i]).join('');
    return (value<0?'-':'')+text+(fraction?'.'+fraction:'');
  };
}

export function sheetSelectionSummary(app:Workbench,container:HTMLElement,storage:string,signal:AbortSignal,refresh:()=>void) {
  const zh=app.language.startsWith('zh');
  const t=(cn:string,en:string)=>zh?cn:en;
  const metrics=[
    ['average',t('平均值','Average')],['count',t('计数','Count')],['numeric',t('数值计数','Number count')],
    ['minimum',t('最小值','Minimum')],['maximum',t('最大值','Maximum')],['sum',t('求和','Sum')],
  ] as const;
  const modes=[
    ['units',t('带中文单位分隔','Chinese units')],['thousands',t('使用千位分隔符','Thousands separator')],
    ['myriads',t('按万位分隔','Group every four digits')],
  ] as const;
  let visible=localStorage.getItem(storage+':visible')!=='false';
  const saved=localStorage.getItem(storage+':grouping');
  let grouping:Grouping=saved==='none'?'none':modes.find(([id])=>id===saved)?.[0]??(zh?'units':'thousands');
  let enabled=new Set(['average','count','sum']);
  try {
    const items:unknown=JSON.parse(localStorage.getItem(storage)??'null');
    if(isList(items))enabled=new Set(metrics.map(([id])=>id).filter(id=>items.includes(id)));
  } catch { /* Use fresh preferences for malformed entries. */ }
  let values:Values|undefined,single=false;
  const bar=element('div','worksheet-summary');
  bar.setAttribute('role','status');
  bar.setAttribute('aria-label',t('选区统计','Selection statistics'));
  bar.setAttribute('aria-haspopup','menu');
  bar.tabIndex=0;
  bar.hidden=true;
  container.append(bar);
  const number=(key:string)=>{
    const value=values?.[key];
    if(key==='sum'&&!values?.numeric)return;
    return typeof value==='number'&&Number.isFinite(value)?value:undefined;
  };
  // Drop low-priority items as a whole. Keep the full set available in the menu.
  function fit(){
    if(bar.hidden||!bar.clientWidth||!container.classList.contains('sheet-status-tools'))return;
    const items=Array.from(bar.querySelectorAll<HTMLElement>('[data-summary]'));
    for(const item of items)item.hidden=false;
    const priority=['maximum','minimum','numeric','count','average','cached','sum','unavailable'];
    let shown=items.length;
    for(const key of priority){
      if(shown<=1||bar.scrollWidth<=bar.clientWidth)break;
      const item=items.find(n=>n.dataset.summary===key);
      if(item){item.hidden=true;shown--}
    }
  }
  const observer=new ResizeObserver(fit);
  observer.observe(bar);
  signal.addEventListener('abort',()=>observer.disconnect(),{once:true});
  function paint(){
    bar.replaceChildren();
    bar.hidden=true;
    if(!values?.count)return;
    const format=formatValue(app.language,grouping);
    const add=(id:string,caption:string,value:number)=>{
      const item=element('span','',caption+format(value));
      item.dataset.summary=id;
      item.dataset.value=String(value);
      bar.append(item);
    };
    bar.toggleAttribute('data-single',single);
    bar.dataset.scope=visible?'visible':'all';
    if(single){
      const value=number('sum');
      if(value!==undefined)add('sum','',value);
    }else for(const [key,caption] of metrics){
      const value=number(key);
      if(value!==undefined&&enabled.has(key))add(key,caption+'=',value);
    }
    const stale=number('unavailable');
    if(stale){
      add('unavailable',t('未计入 ','Not calculated '),stale);
      const cached=number('cachedSum');
      if(stale===values.cachedCount&&cached!==undefined)add('cached',t('缓存合计 ','Cached subtotal '),cached);
    }
    const scope=visible?t('可见','Visible'):t('全部','All');
    bar.dataset.hint=[scope,...Array.from(bar.children,n=>n.textContent)].join(' · ');
    bar.hidden=!bar.childElementCount;
    fit();
  }
  function menu(anchor:Anchor){
    const format=formatValue(app.language,grouping);
    app.popups.menu(anchor,[
      ...metrics.map(([key,caption])=>{
        const value=number(key);
        return {label:caption,checked:enabled.has(key),toggle:true,...(value!==undefined && {shortcut:format(value)}),run:()=>{
          if(!enabled.delete(key))enabled.add(key);
          localStorage.setItem(storage,JSON.stringify([...enabled]));
          paint();
        }};
      }),
      ...modes.map(([mode,caption],i)=>({
        label:caption,checked:grouping===mode,toggle:true,separated:i===0,run:()=>{
          grouping=grouping===mode?'none':mode;
          localStorage.setItem(storage+':grouping',grouping);
          paint();
        },
      })),
      {label:t('只统计可见单元格','Visible cells only'),checked:visible,toggle:true,separated:true,run:()=>{
        visible=!visible;localStorage.setItem(storage+':visible',String(visible));refresh();
      }},
    ]);
  }
  container.addEventListener('contextmenu',event=>{
    if(event.target instanceof Element&&event.target.closest('input,button'))return;
    event.preventDefault();menu(cursor(event));
  },{signal});
  bar.addEventListener('keydown',event=>{
    if(event.key!=='ContextMenu'&&!(event.key==='F10'&&event.shiftKey))return;
    event.preventDefault();menu(bar);
  });
  return {bar,menu,get visible(){return visible},render(next?:Values,isolated=false){
    values=next;single=isolated;paint();
  }};
}
