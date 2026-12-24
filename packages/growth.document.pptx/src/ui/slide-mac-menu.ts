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
import { omitUndefined } from '@mokrew/contracts/field-values';
import type { MenuAction } from '@mokrew/workbench/ui/elements';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Entry={label:string;id?:string;enabled?:boolean;checked?:boolean;radio?:boolean;shortcut?:string;children?:Entry[]};
type Context={
  active:()=>boolean;
  state:()=>{editable:boolean;writing:boolean;slide:boolean;canUndo:boolean;canRedo:boolean;ink:boolean;deckInk:boolean};
  files:()=>MenuAction[];
  windows:()=>MenuAction[];
  trigger:(tab:string,id:string)=>void;
  commandGroups:(tab:string)=>{title:string;controls:HTMLElement[]}[];
  textBox:(vertical:boolean)=>void;
  deleteInk:(all:boolean)=>void;
  close:()=>void;
  search:()=>void;
  mode:HTMLButtonElement;
  undo:HTMLButtonElement;
  redo:HTMLButtonElement;
};
let live='';
export function presentationSystemMenu(app:Workbench,host:HTMLElement,context:Context){
  const api=window.mokrew;
  if(!api?.setPresentationMenu || !api.onPresentationCommand)return {sync:()=>{},dispose:()=>{}};
  const owner=crypto.randomUUID();
  let last='',token='',nonce=0,scheduled=false,disposed=false;
  const local=(zh:string,en:string)=>app.language.startsWith('zh')?zh:en;
  const callbacks=new Map<string,()=>void>();
  const checkable=new Set<string>();
  const publish=(value:string|null)=>{void api.setPresentationMenu?.(value).catch((error: unknown)=>console.error(error))};
  function clear(){
    if(live!==owner)return;
    live=last=token='';
    publish(null);
  }
  const sync=()=>{
    if(disposed||scheduled)return;
    scheduled=true;
    queueMicrotask(()=>{
      scheduled=false;
      if(disposed)return;
      if(!context.active()||!host.isConnected||!host.getClientRects().length){clear();return}
      const state=context.state();
      const editable=state.editable&&state.writing;
      const modal=Boolean(document.querySelector('dialog[open]:modal'));
      const text=document.activeElement?.closest('textarea,input,[contenteditable=true],[data-slide-inline-editor]');
      const disabled=!!modal;
      callbacks.clear();
      checkable.clear();
      const action=(label:string,fn:()=>void,enabled=true,shortcut?:string,checked?:boolean,radio?:boolean):Entry=>{
        const id=String(callbacks.size);
        callbacks.set(id,fn);
        if (checked !== undefined) checkable.add(id);
        return omitUndefined({label,id,enabled:!disabled&&enabled,shortcut,checked,radio});
      };
      const group=(label:string,children:Entry[]):Entry=>({label,children});
      // A menu refresh reads each current tab once. Never retain the index
      // across refreshes: a rebuilt ribbon can replace even a same-ID control.
      function currentTab(tab:string){
        const controls=new Map<string,HTMLElement>();
        const groups=context.commandGroups(tab);
        for(const group of groups)for(const control of group.controls){
          const id=control.dataset.officeCommandId;
          if(id&&!controls.has(id))controls.set(id,control);
        }
        return {groups,controls};
      }
      const tabs=new Map<string,ReturnType<typeof currentTab>>();
      function commands(tab:string){
        let index=tabs.get(tab);
        if(!index){index=currentTab(tab);tabs.set(tab,index)}
        return index;
      }
      const route=(label:string,tab:string,id:string,write=false,shortcut?:string,radio=false)=>{
        const control=commands(tab).controls.get(id);
        const pressed=control?.getAttribute('aria-pressed');
        return action(label,()=>context.trigger(tab,id),state.editable&&(!write||editable)&&!!control&&!control.matches(':disabled'),
          shortcut,pressed==null?undefined:pressed==='true',radio);
      };
      const view=(zh:string,en:string,id:string=en)=>route(local(zh,en),'view',id);
      const align=(zh:string,en:string,id=en)=>route(local(zh,en),'home',id,true,undefined,true);
      const baseline=(zh:string,en:string,value:string)=>{
        const field=commands('home').controls.get('Font alignment');
        const control=field instanceof HTMLSelectElement ? field : undefined;
        return action(local(zh,en),()=>{
          if(!control||control.disabled)return;
          control.value=value;
          control.dispatchEvent(new Event('change',{bubbles:true}));
        },editable&&!!control&&!control.disabled,undefined,control?.value===value,true);
      };
      const files=context.files().map(command=>{
        const label=command.label;
        if(command.children)return group(label,command.children.map(child=>action(child.label,child.run,editable&&!child.disabled)));
        const save=label===app.tr('save');
        const canRead=[app.tr('printPreview'),local('打印','Print'),local('输出为 PDF','Export to PDF'),
          local('检查演示文稿封装','Inspect presentation package'),local('文档属性','Document properties'),
          local('新建演示文稿','New presentation'),local('打开演示文稿','Open presentation'),
          local('演示偏好设置','Presentation preferences')].includes(label);
        return action(label,command.run,!command.disabled&&(editable||canRead),
          save?'CmdOrCtrl+S':label===app.tr('saveAs')?'CmdOrCtrl+Shift+S':label===local('打印','Print')?'CmdOrCtrl+P':undefined);
      });
      const windows=context.windows().map(item=>action(item.label,item.run,true,undefined,item.checked,true));
      const find=()=>route(local('查找','Find'),'home','Find',false,'CmdOrCtrl+F');
      const show=()=>[
        route(local('从头放映','From beginning'),'show','From beginning',false,'F5'),
        route(local('从当前页放映','From current slide'),'show','From current slide',false,'Shift+F5'),
      ];
      function groups(tab:string,skip:string[]=[]){
        const seen=new Set(skip);
        return commands(tab).groups.flatMap(({title,controls})=>{
          const entries=controls.flatMap(control=>{
            if(!(control instanceof HTMLButtonElement))return [];
            const {officeCommandId:id,officeCommand:label}=control.dataset;
            if(!id||label===undefined||seen.has(id))return [];
            seen.add(id);
            return [route(label,tab,id,true)];
          });
          return entries.length?[group(title,entries)]:[];
        });
      }
      const shortcuts=()=>{
        const panel=document.createElement('dialog');
        panel.className='office-slide-quick-editor';
        panel.setAttribute('aria-label',local('快捷键','Keyboard shortcuts'));
        for(const cmd of callbacksForKeys){
          const row=document.createElement('p');
          row.textContent=cmd;
          panel.append(row);
        }
        const close=document.createElement('button');
        close.textContent=app.tr('close');
        close.onclick=()=>panel.close();
        panel.append(close);
        panel.onclose=()=>panel.remove();
        document.body.append(panel);
        panel.showModal();
      };
      const callbacksForKeys:string[]=[];
      const items=[
        group(local('文件','File'),[...files,action(app.tr('close'),context.close,true,'CmdOrCtrl+W')]),
        group(local('编辑','Edit'),[
          action(app.tr('undo'),()=>context.undo.click(),state.editable&&state.canUndo&&!text,'CmdOrCtrl+Z'),
          action(app.tr('redo'),()=>context.redo.click(),state.editable&&state.canRedo&&!text,'CmdOrCtrl+Shift+Z'),
          action(context.mode.ariaLabel??app.tr('edit'),()=>context.mode.click(),!context.mode.disabled),
          find(),route(local('替换文字','Replace text'),'home','Replace text',true),
          route(local('复制幻灯片','Duplicate slide'),'insert','Duplicate slide',true),
          route(local('删除幻灯片','Delete slide'),'home','Delete slide',true),
          group(local('标记','Markup'),[
            action(local('删除本页的墨迹对象','Remove ink on this slide'),()=>context.deleteInk(false),editable&&state.ink),
            action(local('删除所有墨迹对象','Remove all ink'),()=>context.deleteInk(true),editable&&state.deckInk),
          ]),
        ]),
        group(local('视图','View'),[
          view('普通','Normal'),view('幻灯片浏览','Slide sorter'),view('备注页','Notes page'),view('阅读视图','Reading view'),
          group(local('母版','Master'),[view('幻灯片母版','Slide Master'),view('备注母版','Notes Master'),view('讲义母版','Handout Master')]),
          view('导航窗格','Navigation pane'),view('属性窗格','Properties pane'),view('标尺','Ruler'),view('网格','Grid'),view('参考线','Guides','Show guides'),
          route(local('页眉和页脚','Header and footer'),'insert','Header and footer',true),...show(),
        ]),
        group(local('插入','Insert'),[
          route(local('新建幻灯片','New slide'),'insert','New slide',true),
          group(local('图片','Picture'),[route(local('本地图片','Local picture'),'insert','Picture',true)]),
          group(local('视频和音频','Video and audio'),[
            route(local('文件中的视频','Video from file'),'insert','Video',true),
            route(local('文件中的音频','Audio from file'),'insert','Audio',true),
          ]),
          group(local('文本框','Text box'),[
            action(local('横向文本框','Horizontal text box'),()=>context.textBox(false),editable&&state.slide),
            action(local('竖向文本框','Vertical text box'),()=>context.textBox(true),editable&&state.slide),
          ]),
          ...groups('insert',['Picture','Video','Audio','New slide','Text box']),
        ]),
        group(local('格式','Format'),[
          group(local('对齐方式','Alignment'),[align('左对齐','Align left'),align('居中','Center'),align('右对齐','Align right'),
            align('两端对齐','Justify'),align('分散对齐','Distributed')]),
          ...['Font','Paragraph','Bullets','Numbering','Replace fonts'].flatMap(id=>{
            const current=commands('home').controls.get(id);
            return current instanceof HTMLButtonElement?[route(current.ariaLabel??id,'home',id,true)]:[];
          }),
          route(local('设置背景格式','Format background'),'design','Format background',true),
          route(local('从文件套用主题','Apply theme from file'),'design','Apply theme from file',true),
          group(local('文字对齐方式','Font alignment'),[baseline('顶端对齐','Top','t'),baseline('居中','Center','ctr'),
            baseline('罗马方式对齐','Roman baseline','base'),baseline('底端对齐','Bottom','b')]),
        ]),
        group(local('工具','Tools'),[
          route(local('拼写检查','Check spelling'),'review','Spell-check current slide'),
          route(local('设置拼写检查语言','Set proofing language'),'review','Set proofing language'),
          route(local('繁转简','Traditional to Simplified'),'review','Traditional to Simplified',true),
          route(local('简转繁','Simplified to Traditional'),'review','Simplified to Traditional',true),
          route(local('文档比对','Compare presentations'),'review','Compare presentations'),
          route(local('文档加密','Encrypt presentation'),'review','Encrypt presentation'),
          route(local('幻灯片大小','Slide size'),'design','Aspect ratio'),view('选择窗格','Selection pane'),
        ]),
        group(local('幻灯片放映','Slide show'),[...show(),...groups('show',['From beginning','From current slide'])]),
        group(local('工作区','Workspace'),[view('打开第二视图','Open second view'),view('重排窗口','Arrange windows')]),
        group(local('窗口','Window'),windows),
        group(local('帮助','Help'),[action(local('查找命令','Find commands'),context.search,state.editable),find(),
          action(local('快捷键','Keyboard shortcuts'),shortcuts)]),
      ];
      tabs.clear();
      for(const item of items.flatMap(section=>section.children??[])){
        if(item.shortcut)callbacksForKeys.push(item.label+'    '+item.shortcut.replace('CmdOrCtrl+','⌘').replace('Shift+','⇧'));
      }
      const signature=JSON.stringify(items);
      if(live===owner&&signature===last)return;
      live=owner;
      token=owner+':'+(++nonce);
      last=signature;
      publish(JSON.stringify({token,items}));
    });
  };
  const unsubscribe=api.onPresentationCommand((version,id)=>{
    if(disposed||version!==token||live!==owner||!context.active()||document.querySelector('dialog[open]:modal'))return;
    const callback=callbacks.get(id);
    if(!callback)return;
    callback();
    // A native checkbox can toggle even if the action was cancelled.
    // Replacing the whole menu while a search field regains focus can
    // invalidate the following click, so ordinary actions reuse their menu.
    if (checkable.has(id)) last='';
    sync();
  });
  const observed=new ResizeObserver(sync);
  observed.observe(host);
  const watch=new MutationObserver(sync);
  watch.observe(document.body,{attributes:true,subtree:true,attributeFilter:['open']});
  for(const button of [context.undo,context.redo])watch.observe(button,{attributes:true,attributeFilter:['disabled']});
  document.addEventListener('focusin',sync);
  document.addEventListener('focusout',sync);
  window.addEventListener('focus',sync);
  return {sync,dispose:()=>{
    disposed=true;
    observed.disconnect();
    watch.disconnect();
    unsubscribe();
    window.removeEventListener('focus',sync);
    document.removeEventListener('focusin',sync);
    document.removeEventListener('focusout',sync);
    clear();
  }};
}
