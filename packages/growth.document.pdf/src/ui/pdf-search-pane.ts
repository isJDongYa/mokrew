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
import { button, element, input } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';

export type PdfSearchResults={query:string;matches:Fields[];index:number;partial:boolean;truncated:boolean};

export function createPdfSearchPane(local:(value:Caption)=>string,actions:{
  changed:(query:string)=>void;
  find:(value:string,direction:number)=>void;
  move:(result:PdfSearchResults,index:number)=>void;
  replace:()=>void;
  restore:()=>void;
  label:(page:number)=>string;
}) {
  const root=element('aside','pdf-results');
  root.hidden=true;
  const title=local(['查找结果','Find results']);
  root.setAttribute('aria-label',title);
  const header=element('header');
  const total=element('strong','',title);
  total.setAttribute('role','status');
  const list=element('div','pdf-result-rows');
  const changed=element('output','pdf-result-change');
  changed.hidden=true;
  changed.setAttribute('aria-live','polite');
  const field=input(local(['在 PDF 中查找','Find in PDF']),'','search');
  const controls=element('div','pdf-query');
  const close=()=>{
    root.hidden=true;
    actions.restore();
  };
  const clear=button(local(['清空查询','Clear query']),()=>{
    field.value='';
    actions.changed('');
    field.focus();
  },'x');
  const search=button(local(['搜索全文','Search document']),()=>actions.find(field.value,1),'search');
  const replace=button(local(['预览文字替换','Review replacements']),actions.replace);
  const pin=button(local(['固定查找结果','Pin results']),()=>{
    pin.setAttribute('aria-pressed',String(pin.getAttribute('aria-pressed')!=='true'));
    describePin();
  },'pin');
  function describePin(){
    pin.title=pin.dataset.hint=pin.getAttribute('aria-pressed')==='true'
      ?local(['已固定在此文档，点击纸面保留结果栏','Pinned in this document. Clicking the page keeps results open'])
      :local(['点击纸面收起结果栏，保留查询','Click the page to hide results and keep the query']);
  }
  pin.setAttribute('aria-pressed','true');
  describePin();
  header.append(total,pin,button(local(['关闭查找结果','Close results']),close,'x'));
  controls.append(field,clear,search);
  const flags=element('div','pdf-search-flags');
  const condition=(name:Caption)=>{
    const toggle=button(local(name),()=>{
      toggle.setAttribute('aria-pressed',String(toggle.getAttribute('aria-pressed')!=='true'));
      actions.changed(field.value);
      if(field.value.trim())actions.find(field.value,1);
    });
    toggle.setAttribute('aria-pressed','false');
    return toggle;
  };
  const exactCase=condition(['区分大小写','Match case']),wholeWord=condition(['全词匹配','Whole words']);
  flags.append(exactCase,wholeWord,replace);
  root.append(header,controls,flags,changed,list);
  field.addEventListener('input',()=>actions.changed(field.value));
  root.addEventListener('keydown',event=>{
    if(event.isComposing || event.defaultPrevented) return;
    if(event.key==='Escape') {
      event.preventDefault();event.stopPropagation();close();
    } else if(event.target===field && event.key==='Enter') {
      event.preventDefault();actions.find(field.value,event.shiftKey?-1:1);
    }
  });
  let displayed:PdfSearchResults|undefined;
  function mark(result:PdfSearchResults) {
    if(displayed!==result) return;
    const row=list.children.item(result.index);
    list.querySelector('[aria-current]')?.removeAttribute('aria-current');
    row?.setAttribute('aria-current','true');
    if(!root.hidden)row?.scrollIntoView({block:'nearest'});
    total.textContent=title+' · '+(result.index>=0?(result.index+1)+' / ':'')+result.matches.length+(result.truncated?'+':'');
  }
  function render(result?:PdfSearchResults) {
    if(result && displayed===result) { mark(result);return }
    changed.hidden=true;
    changed.textContent='';
    list.replaceChildren();
    total.textContent=title;
    displayed=result;
    if(!result)return;
    const fragment=document.createDocumentFragment();
    const counts=new Map<number,number>();
    for(const [index,match] of result.matches.entries()){
      const page=Number(match.page);
      const ordinal=(counts.get(page)??0)+1;
      counts.set(page,ordinal);
      const label=actions.label(page);
      const source=match.source==='ocr' ? 'OCR' : match.source==='mixed' ? local(['混合','Mixed']) : local(['原文','Native']);
      const name=(index+1)+'　'+page+(label && label!==String(page)?' · '+label:'')+'　'+source+' #'+ordinal;
      const row=button(name,()=>actions.move(result,index),undefined,'pdf-result-row');
      row.dataset.match=String(index+1);
      row.dataset.page=String(page);
      const excerpt=String(match.excerpt??'');
      row.setAttribute('aria-label',name+' '+excerpt);
      row.replaceChildren(element('strong','',name),element('span','',excerpt));
      fragment.append(row);
    }
    list.append(fragment);
    mark(result);
  }
  return {root,render,mark,close,
    replaced:(summary:string)=>{changed.textContent=summary;changed.hidden=false},
    state:()=>({query:field.value,hidden:root.hidden,pin:pin.getAttribute('aria-pressed')==='true',
      exact:exactCase.getAttribute('aria-pressed')==='true',whole:wholeWord.getAttribute('aria-pressed')==='true'}),
    restore:(state:{query:string;hidden:boolean;pin:boolean;exact:boolean;whole:boolean},result?:PdfSearchResults)=>{
      field.value=state.query;
      pin.setAttribute('aria-pressed',String(state.pin));
      describePin();
      exactCase.setAttribute('aria-pressed',String(state.exact));
      wholeWord.setAttribute('aria-pressed',String(state.whole));
      root.hidden=state.hidden;
      render(result);
    },
    pageClicked:()=>{if(pin.getAttribute('aria-pressed')==='false')root.hidden=true},
    setQuery:(value:string)=>{if(value!==field.value) field.value=value},
    editable:(enabled:boolean)=>{replace.hidden=!enabled},
    options:()=>({matchCase:exactCase.getAttribute('aria-pressed')==='true',wholeWord:wholeWord.getAttribute('aria-pressed')==='true'}),
    open:(query:string,result?:PdfSearchResults,focus=false)=>{
      field.value=query;
      root.hidden=false;
      render(result);
      if(focus){field.focus({preventScroll:true});field.select()}
    }};
}
