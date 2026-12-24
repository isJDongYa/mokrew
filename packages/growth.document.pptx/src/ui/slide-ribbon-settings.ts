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
import { isList, isObject } from '@mokrew/contracts/field-values';
import { button, element, type MenuAction } from '@mokrew/workbench/ui/elements';
import type { SlideEditorHost } from './slide-editor-host.js';

export function attachSlideRibbon(commands: SlideEditorHost['commands'], publishPdf: () => Promise<void>) {
  commands.officeRibbon.attachSlides((app, head, body, actions, readFolded, setFolded, fit, resetPins) => {
    const key = app.storage(':slide-ribbon-layout');
    const label = (zh: string, en: string) => app.language.startsWith('zh') ? zh : en;
    const print = () => app.act(commands.printDocument);
    const buttons = {
      save: commands.quickSave,
      pdf: button(label('输出为 PDF', 'Export to PDF'), () => app.act(publishPdf), 'file-down'),
      print: button(label('打印', 'Print'), print, 'printer'),
      preview: button(app.tr('printPreview'), print, 'file-search'),
      undo: commands.undo,
      redo: commands.redo,
    };
    const controls = Object.entries(buttons).map(([id, node]) => ({ id, node, label: node.getAttribute('aria-label') ?? id }));
    const defaults = Object.keys(buttons);
    let names=false,centered=true,compact=true,hidden:string[]=[],order=[...defaults];
    let modal:HTMLDialogElement|undefined;
    function load(){
      try {
        const source:unknown=JSON.parse(localStorage.getItem(key)??'{}');
        if(!isObject(source))return;
        const saved=source;
        names=saved.names===true;
        centered=saved.centered!==false;
        compact=saved.compact!==false;
        const ids=(v:unknown)=>isList(v)?v.filter((id):id is string=>typeof id==='string'&&defaults.includes(id)):[];
        hidden=ids(saved.hidden);
        order=[...new Set([...ids(saved.order),...defaults])];
      }catch{ /* Keep the default ribbon when preferences are unavailable. */ }
    }
    function render(){
      head.toggleAttribute('data-slide-left',!centered);
      body.toggleAttribute('data-slide-left',!centered);
      body.toggleAttribute('data-slide-labels',names);
      body.toggleAttribute('data-slide-scroll',!compact);
      order.forEach((id,i)=>{
        const node=controls.find(item=>item.id===id)?.node;
        if(!node)return;
        node.toggleAttribute('data-quick-hidden',hidden.includes(id));
        if (actions.children[i] !== node) actions.insertBefore(node, actions.children[i] ?? null);
      });
    }
    function commit(){
      localStorage.setItem(key,JSON.stringify({names,centered,compact,order,hidden}));
      render();
      fit();
    }
    function customize(){
      if(modal?.open)return;
      let sequence=order.slice();
      let omitted=new Set(hidden);
      let reset=false;
      const title=label('自定义命令','Customize commands');
      const dialog=modal=element('dialog','office-slide-quick-editor');
      dialog.setAttribute('aria-label',title);
      const list=element('div','office-slide-command-list');
      const paint=(focus?:string)=>{
        list.replaceChildren(...sequence.flatMap((id,i)=>{
          const item=controls.find(n=>n.id===id);
          if(!item)return [];
          const row=element('div','office-row');
          row.dataset.quickId=id;
          const text=element('label','office-row');
          const shown=element('input');
          shown.type='checkbox';
          shown.checked=!omitted.has(id);
          shown.addEventListener('change',()=>{if(shown.checked)omitted.delete(id);else omitted.add(id)});
          text.append(shown,item.label);
          const arrow=(delta:number,caption:string)=>{
            const target=i+delta;
            const move=button(caption+' '+item.label,()=>{
              sequence.splice(i,1);
              sequence.splice(target,0,id);
              paint(id);
            },delta===1?'arrow-down':'arrow-up');
            move.disabled=target<0||target>=sequence.length;
            return move;
          };
          row.append(text,arrow(-1,label('上移','Move up')),arrow(1,label('下移','Move down')));
          return [row];
        }));
        if(focus)list.querySelector<HTMLInputElement>('[data-quick-id="'+focus+'"] input')?.focus();
      };
      const footer=element('footer','office-row');
      footer.append(button(label('重置','Reset'),()=>{
        sequence=defaults.slice();
        omitted.clear();
        reset=true;
        paint();
      }),button(label('取消','Cancel'),()=>dialog.close()),button(label('确定','OK'),()=>{
        order=sequence;
        hidden=[...omitted];
        dialog.close();
        commit();
        if(reset)resetPins();
      }));
      dialog.append(element('strong','',title),list,footer);
      dialog.addEventListener('close',()=>{dialog.remove();if(modal===dialog)modal=undefined},{once:true});
      paint();
      document.body.append(dialog);
      dialog.showModal();
    }
    const change=(id:string)=>{hidden=hidden.includes(id)?hidden.filter(item=>item!==id):[...hidden,id];commit()};
    const option=(name:string,on:boolean,run:()=>void):MenuAction=>({label:name,checked:on,checkedRole:'menuitemcheckbox',run});
    function items():MenuAction[]{
      return [
        option(label('显示功能区','Show ribbon'),!readFolded(),()=>setFolded(!readFolded())),
        option(label('显示功能区分组名','Show group names'),names,()=>{names=!names;commit()}),
        option(label('功能区按钮居中','Center controls'),centered,()=>{centered=!centered;commit()}),
        option(label('功能区自动折叠','Collapse groups automatically'),compact,()=>{compact=!compact;commit()}),
        {label:label('快速访问工具栏','Quick Access Toolbar'),run:()=>{},children:
          controls.map(c=>option(c.label,!hidden.includes(c.id),()=>change(c.id)))},
        {label:label('自定义命令','Customize commands'),run:customize},
      ];
    }
    head.addEventListener('contextmenu',event=>{
      if(!head.classList.contains('office-slide-head')||event.defaultPrevented||event.target instanceof HTMLInputElement)return;
      event.preventDefault();
      event.stopPropagation();
      app.popups.menu(new DOMRect(event.clientX,event.clientY,0,0),items());
    });
    return {
      items,
      refresh:()=>{load();render()},
      dispose:()=>modal?.close(),
    };
  });
}
