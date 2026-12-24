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
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export type MergeCase='column'|'columns'|'split'|'continue';
const ask=['ask',['询问','Ask']] as const;
const basic=['normal',['常规合并','Regular merge']] as const;
const choices:Record<MergeCase,readonly [Caption,readonly (readonly [string,Caption])[]]>={
  column:[['单列合并','Merge a single column'],[ask,basic,['equal',['合并相同单元格','Merge equal cells']]]],
  columns:[['多列合并','Merge multiple columns'],[ask,basic,['join',['合并内容','Merge contents']]]],
  split:[['拆分单列合并单元格','Split one merged column'],[ask,['normal',['常规拆分','Unmerge']],['fill',['拆分并填充内容','Unmerge and fill']]]],
  continue:[['合并相同单元格后','After merging equal cells'],[
    ['ask',['提示合并下方相同单元格','Ask about matching cells below']],['stop',['不继续检查','Stop at selection']],
  ]],
};
function savePreference(app:Workbench,key:MergeCase,value:string){
  localStorage.setItem(app.storage(':sheet:merge:'+key),value);
}
export function mergePreference(app:Workbench,key:MergeCase){
  const value=localStorage.getItem(app.storage(':sheet:merge:'+key));
  return choices[key][1].some(([v])=>value===v)?value:'ask';
}
export function mergeSettings(app:Workbench){
  const label=(caption:Caption)=>officeLabel(app,caption);
  const box=element('dialog','sheet-merge-settings');
  const title=label(['设置默认合并方式','Default merge actions']);
  box.setAttribute('aria-label',title);
  const form=element('form');
  form.append(element('strong','',title));
  const controls=new Map<MergeCase,HTMLSelectElement>();
  for(const key of ['column','columns','split','continue'] as const){
    const [caption,options]=choices[key];
    const control=element('select');
    for (const [value,display] of options)control.append(new Option(label(display),value));
    control.dataset.mergeSetting=key;
    control.value=mergePreference(app,key)??'ask';
    controls.set(key,control);
    form.append(field(label(caption),control));
  }
  const actions=element('div','actions');
  const submit=button(label(['确定','OK']),()=>{});
  submit.type='submit';
  actions.append(button(app.tr('cancel'),()=>box.close()),submit);
  form.append(actions);
  form.onsubmit=e=>{
    e.preventDefault();
    for(const [key,control] of controls)savePreference(app,key,control.value);
    box.close();
  };
  box.append(form);box.onclose=()=>box.remove();document.body.append(box);box.showModal();
}

function picture(key:MergeCase,alternate:boolean){
  const wrap=element('span','sheet-merge-example');
  wrap.setAttribute('aria-hidden','true');
  const cells=(values:string[],split:boolean)=>{
    const group=element('span','sheet-merge-example-cells');
    for(const value of values)group.append(element('span','',value));
    if(split)group.classList.add('is-split');
    return group;
  };
  const single=key==='column';
  const values=single?['A','A','B']:['A','B','C'];
  const before=key==='split'?['A']:values;
  const after=key==='split'?['A',alternate?'A':'',alternate?'A':'']:alternate?(single?['A','B']:['A\nB\nC']):['A'];
  wrap.append(cells(before,key!=='split'),element('span','','→'),cells(after,after.length>1));
  return wrap;
}
export function askMerge(app:Workbench,key:MergeCase,detail:string,normal:string,alternative:string,
  commit:(alternate:boolean)=>void,remember=true){
  const title=(caption:Caption)=>officeLabel(app,caption);
  const box=element('div','menu sheet-merge-confirm');
  box.setAttribute('role','menu');
  box.setAttribute('aria-label',title(['选择合并或拆分方式','Choose how to merge or split']));
  box.append(element('div','menu-label',detail));
  const cards=element('div','sheet-merge-cards');
  const rememberChoice=input('','','checkbox');
  const [a,b]=[normal,alternative].map((caption,i)=>{
    const item=button(caption,()=>choose(i===1));
    item.dataset.choice=i?'alternate':'normal';
    item.setAttribute('role','menuitem');
    item.replaceChildren(picture(key,i===1),element('span','',caption));
    cards.append(item);
    return item;
  });
  let other=key==='column'||key==='columns';
  function choose(value:boolean){
    other=value;
    a?.setAttribute('aria-pressed',String(!value));
    b?.setAttribute('aria-pressed',String(value));
  }
  choose(other);
  const actions=element('div','actions');
  if(remember)actions.append(field(title(['记住此次操作','Remember my choice']),rememberChoice));
  const confirm=button(title(['确定','OK']),()=>{
    if(remember&&rememberChoice.checked){
      const next=choices[key][1][other?2:1];
      if(next)savePreference(app,key,next[0]);
    }
    app.popups.close(true);commit(other);
  });
  actions.append(button(app.tr('cancel'),()=>app.popups.close(true)),confirm);
  for(const child of actions.querySelectorAll('button'))child.setAttribute('role','menuitem');
  box.append(cards,actions);
  box.onkeydown=e=>{
    if(e.key==='ArrowLeft'||e.key==='ArrowRight'){
      e.preventDefault();choose(e.key==='ArrowRight');(other?b:a)?.focus();
    }
    if(e.key==='Tab'){
      const nodes=[...box.querySelectorAll<HTMLElement>('button,input')];
      const at=nodes.findIndex(item=>item===document.activeElement);
      e.preventDefault();nodes[(at+(e.shiftKey?-1:1)+nodes.length)%nodes.length]?.focus();
    }
  };
  app.popups.open(new DOMRect(Math.max(0,innerWidth/2-245),Math.max(0,innerHeight/2-155),0,0),box,true,true);
  (other?b:a)?.focus();
}
