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
import { readWordPreference, wordValues } from './word-values.js';
import type { WordEditorHost } from './word-editor.js';
import type { createWordFileSession } from './word-file-session.js';
import type { createWordPrinter } from './word-printer.js';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { QuickAction } from '@mokrew/document/ui/office-ribbon';
import { button, element, field, icon, type MenuAction } from '@mokrew/workbench/ui/elements';
import type { Workbench } from '@mokrew/growth.web/ui/web';

import { itemAt, isList, object } from '@mokrew/contracts/field-values';

type Preferences = {order:string[]; names:boolean; center:boolean; auto:boolean};

export function wordQuickAccess(app:Workbench, ribbon:HTMLElement, firstPin:HTMLElement,
  buttons:QuickAction[], folded:()=>boolean, fold:(value:boolean)=>void,
  fit:()=>void, hold?:()=>()=>void) {
  const l=(zh:string,en:string)=>app.language==='en'?en:zh;
  const storage=app.storage(':word-quick-toolbar');
  const usable=buttons.filter(b=>!b.unavailable);
  const defaults=usable.filter(b=>b.standard).map(b=>b.id);
  const known=(id:unknown):id is string=>typeof id==='string' && usable.some(b=>b.id===id);
  const name=(b:QuickAction)=>b.label??b.control.getAttribute('aria-label')??b.id;
  const fresh=():Preferences=>({order:[...defaults],names:false,center:true,auto:true});
  let state=fresh();
  const lastPositions=new Map<string,number>();
  function read() {
    state=fresh();
    lastPositions.clear();
    try {
      const data=object(readWordPreference(storage));
      if(isList(data.order))state.order=[...new Set(wordValues(data.order).filter(known))];
      for(const key of ['names','center','auto'] as const)
        if(typeof data[key]==='boolean')state[key]=data[key];
    } catch { /* Keep the default toolbar when the saved preference is invalid. */ }
  }
  function apply(save=true) {
    if(save)localStorage.setItem(storage,JSON.stringify(state));
    ribbon.toggleAttribute('data-word-group-names',state.names);
    ribbon.toggleAttribute('data-word-start',!state.center);
    for(const b of buttons) {
      b.control.hidden=!state.order.includes(b.id);
      b.control.dataset.wordQuick=b.id;
    }
    for(const id of state.order){
      const entry=usable.find(b=>b.id===id);
      if(entry)firstPin.before(entry.control);
    }
    fit();
  }
  function reset() {
    state=fresh();
    lastPositions.clear();
    apply();
  }
  function toggle(id:string) {
    const old=state.order.indexOf(id);
    if (old>=0) {
      lastPositions.set(id,old);
      state.order.splice(old,1);
    } else {
      const later=usable.slice(usable.findIndex(b=>b.id===id)+1);
      const next=state.order.findIndex(value=>later.some(b=>b.id===value));
      const position=lastPositions.get(id)??(next<0?state.order.length:next);
      state.order.splice(position,0,id);
    }
    apply();
  }
  function edit(anchor:HTMLButtonElement) {
    const restore=hold?.();
    const order=[...state.order];
    const title=l('自定义快捷工具栏','Customize Quick Access Toolbar');
    const dialog=element('dialog','word-quick-editor');
    dialog.setAttribute('aria-label',title);
    const source=element('select'), chosen=element('select');
    const sourceLabel=l('可选命令','Available commands'), chosenLabel=l('当前按钮','Current buttons');
    for(const [list,label] of [[source,sourceLabel],[chosen,chosenLabel]] as const){
      list.size=10;
      list.setAttribute('aria-label',label);
    }
    const add=button(l('添加','Add'),()=>{
      if(source.value) {order.push(source.value);refresh(order.length-1)}
    });
    const remove=button(l('移除','Remove'),()=>{
      const i=chosen.selectedIndex;
      if(i>=0){order.splice(i,1);refresh(i)}
    });
    function move(by:number){
      const at=chosen.selectedIndex;
      if(at<0||!order[at+by])return;
      const item=itemAt(order.splice(at,1), 0);
      order.splice(at+by,0,item);
      refresh(at+by);
    }
    const up=button(l('上移','Move up'),()=>move(-1));
    const down=button(l('下移','Move down'),()=>move(1));
    function enable(){
      add.disabled=!source.value;
      remove.disabled=!chosen.value;
      up.disabled=chosen.selectedIndex<=0;
      down.disabled=!chosen.value||chosen.selectedIndex===order.length-1;
    }
    function refresh(index=0) {
      const option=(b:QuickAction)=>new Option(name(b),b.id);
      source.replaceChildren(...usable.filter(b=>!order.includes(b.id)).map(option));
      chosen.replaceChildren(...order.flatMap(id=>{const entry=usable.find(b=>b.id===id);return entry?[option(entry)]:[]}));
      source.selectedIndex=0;
      chosen.selectedIndex=Math.min(index,order.length-1);
      enable();
    }
    const body=element('div','word-quick-lists'), tools=element('div','word-quick-moves');
    tools.append(add,remove,up,down);
    body.append(field(sourceLabel,source),tools,field(chosenLabel,chosen));
    const end=element('div','word-quick-end');
    end.append(button(l('取消','Cancel'),()=>dialog.close()),button(l('确定','OK'),()=>{
      state.order=order;lastPositions.clear();apply();dialog.close();
    },undefined,'primary'));
    dialog.append(element('h2','',title),body,end);
    source.addEventListener('change',enable);
    chosen.addEventListener('change',enable);
    source.addEventListener('dblclick',()=>add.click());
    chosen.addEventListener('dblclick',()=>remove.click());
    dialog.addEventListener('close',()=>{
      dialog.remove();
      if(anchor.isConnected) {anchor.focus({preventScroll:true});restore?.()}
    },{once:true});
    refresh();
    document.body.append(dialog);
    dialog.showModal();
  }
  function menu(anchor:HTMLButtonElement,pins:MenuAction[],resetPins:()=>void) {
    const restore=hold?.();
    const flags:MenuAction[]=([
      ['names',l('显示功能区分组名','Show group names')],
      ['center',l('功能区按钮居中','Center ribbon buttons')],
      ['auto',l('功能区自动折叠','Auto-collapse ribbon')],
    ] as const).map(([key,label])=>({label,checkbox:true,checked:state[key],run:()=>{
      state[key]=!state[key];apply();
    }}));
    const commands:MenuAction[]=usable.filter(b=>b.id!=='save-as').map(b=>({
      label:name(b),checkbox:true,checked:state.order.includes(b.id),run:()=>toggle(b.id),
    }));
    commands.push({label:l('其他命令…','More commands…'),separated:true,run:()=>edit(anchor)});
    const entries:MenuAction[]=[
      {label:l('显示功能区','Show ribbon'),checkbox:true,checked:!folded(),run:()=>fold(!folded())},...flags,
      {label:l('自定义命令','Customize commands'),separated:true,children:commands,run:()=>{}},
      {label:l('固定常用命令','Pin common commands'),children:pins.map(b=>({...b,checkbox:true})),disabled:!pins.length,run:()=>{}},
      {label:l('恢复默认快捷工具栏','Reset Quick Access Toolbar'),separated:true,run:()=>{resetPins();reset()}},
    ];
    anchor.setAttribute('aria-expanded','true');
    app.popups.menu(anchor,entries,{caption:l('功能区','Ribbon'),onClose:()=>{
      anchor.setAttribute('aria-expanded','false');restore?.();
    }});
  }
  return {menu,load:()=>{read();apply(false)},auto:()=>state.auto};
}

export function wordQuickActions(shell: WordEditorHost, files: ReturnType<typeof createWordFileSession>, print: ReturnType<typeof createWordPrinter>): QuickAction[] {
  const { app, quickSave, saveCurrentAs, undo, redo, shortcutPrefix } = shell;
  const local = (caption: Caption) => officeLabel(app, caption);
  const wordDirectPrint=button(local(['打印','Print']),()=>app.act(()=>print(undefined, 'print')),'printer','word-quick-extra');
  wordDirectPrint.dataset.wordDirectPrint='';
  const wordQuickPrint = button(app.tr('printPreview'),()=>app.act(()=>print()),'printer','word-preview-button');
  wordQuickPrint.append(icon('search'));
  wordQuickPrint.dataset.hint+=' · '+(navigator.platform.startsWith('Mac')?'⌘⌥P':'Ctrl+Alt+P');
  const wordQuickSaveAs = button(app.tr('saveAs'),saveCurrentAs,'save-all','word-quick-extra');
  const wordQuickPdf = button(local(['导出 PDF','Export PDF']),()=>app.act(()=>print(undefined, 'pdf')),'file-down','word-quick-extra');
  const quickNew=button(local(['新建','New']),() => files.newWordDraft(),'file-plus','word-quick-extra');
  const quickOpen=button(local(['打开','Open']),() => files.chooseLocalWordDocument(),'folder-open','word-quick-extra');
  const quickDuplex=button(local(['手动双面打印','Manual duplex printing']),()=>app.act(()=>print(undefined,'manual')),'printer','word-quick-extra word-quick-duplex');
  const quickDirect=button(local(['直接打印','Quick print']),()=>app.act(()=>print(undefined,'quick')),'printer','word-quick-extra word-quick-direct');
  quickDirect.append(icon('zap'));
  quickDuplex.append(icon('copy'));
  wordDirectPrint.dataset.hint+= ' · '+shortcutPrefix+'P';
  wordQuickPdf.dataset.hint=local(['输出为 PDF','Export PDF']);
  return [
    {id:'new',control:quickNew},{id:'open',control:quickOpen},
    {id:'save',control:quickSave,standard:true},
    {id:'pdf',control:wordQuickPdf,label:local(['输出为PDF','Export PDF']),standard:true,unavailable:!window.mokrew?.wordPrintPdf},
    {id:'print',control:wordDirectPrint,standard:true},{id:'preview',control:wordQuickPrint,standard:true},
    {id:'direct',control:quickDirect},{id:'manual',control:quickDuplex},
    {id:'undo',control:undo,label:local(['撤消','Undo']),standard:true},
    {id:'redo',control:redo,label:local(['恢复','Redo']),standard:true},
    {id:'save-as',control:wordQuickSaveAs},
  ];
}
