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
import type {WorkbookDataSourceRecord as Link} from '@mokrew/contracts/spreadsheet-package';
import { button, element, icon, input } from '@mokrew/workbench/ui/elements';
import { optionalField, itemAt, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import { invoke } from '@mokrew/workbench/ui/panel-tools';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';
import type {DataContext} from './sheet-local-data.js';

// Paths in the workbook are display data, never authority to access a file.
// Only a path returned by the local picker can become a session source.
function resolvedPath(link:Link,workbook:string|undefined){
  const uri=link.target??'';
  if(!uri||uri.startsWith('/'))return uri;
  try{
    const base=workbook?.startsWith('/')?new URL('file:///'):undefined;
    if(base&&workbook)base.pathname=workbook.replace(/%/gu,'%25');
    const url=new URL(uri.replace(/\\/gu,'/'),base);
    if(url.protocol==='file:'&&!url.host&&!/%2f/iu.test(url.pathname))return decodeURIComponent(url.pathname);
  }catch{/* An unresolvable relationship may still be displayed and replaced. */}
  return uri;
}
function directory(path:string) {
  return path.slice(0,Math.max(0,path.lastIndexOf('/'),path.lastIndexOf('\\')));
}
const issue=(e:unknown)=>e instanceof Error?e.message:String(e);

export function openEditLinks(tools:OfficeTools,context:DataContext,initial:Link[],load:()=>Promise<Link[]>,
    extensions:string[],search:(query:string)=>Promise<Fields>){
  const {app}=tools;
  const {workspace}=context.scope;
  const t=(zh:string,en:string)=>tools.label([zh,en]);
  const title=t('编辑链接','Edit links'),closeLabel=t('关闭','Close'),cancel=t('取消','Cancel');
  const dialog=element('dialog','sheet-settings sheet-edit-links');
  dialog.ariaLabel=title;
  const header=element('div','sheet-link-header');
  const main=element('div','sheet-link-main');
  const table=element('div','sheet-link-table');
  const headings=element('div','sheet-link-headings');
  headings.append(element('span','',t('源','Source')),element('span','',t('状态','Status')));
  const list=element('div','sheet-link-list');
  list.setAttribute('role','listbox');list.ariaLabel=t('链接源','Linked workbooks');
  table.append(headings,list);
  const buttons=element('div','sheet-link-actions');
  main.append(table,buttons);
  const path=element('div','sheet-link-location');
  const details=element('div','sheet-link-details');
  const message=element('div','sheet-link-message');
  message.setAttribute('role','status');
  const footer=element('div','sheet-link-footer');
  const prompts=element('div','sheet-link-prompts');prompts.hidden=true;
  const statuses=new Map<string,string>();
  let links=initial,selected=0,version=context.current(),busy=false;
  const location=(row:Link)=>resolvedPath(row,version?.path);
  const stale=t('工作簿已更改，请重新打开编辑链接。','Workbook changed. Reopen Edit links.');
  const current=()=>{
    const now=context.current();
    if(!dialog.open||!version||now?.id!==version.id||now.revision!==version.revision)throw new Error(stale);
  };
  const close=()=>{if(!busy){dialog.close();dialog.remove()}};
  dialog.oncancel=event=>{event.preventDefault();close()};
  const error=t('错误: 未找到源','Error: Source not found');
  const missing=t('未选择本地源','Local source not selected');
  const cache=(row:Link)=>row.cacheState==='saved'?t('已保存缓存','Saved cache'):t('无缓存','No cache');
  const authorized=(row:Link)=>{
    const path=context.authorized.get(row.part);
    // Undo/redo can relink a part or bring back one removed earlier.
    return path&&path===location(row)?path:undefined;
  };
  async function run(fn:(row:Link)=>Promise<void>){
    const row=links[selected];
    if(!row||busy)return;
    busy=true;dialog.inert=true;message.textContent='';
    try{current();await fn(row)}
    catch(e){message.textContent=issue(e)}
    finally{busy=false;dialog.inert=false}
  }
  function choose(caption:string,callback:(row:Link,path:string)=>Promise<void>){
    if(busy||!links[selected])return;
    const row=itemAt(links, selected);
    let file='';
    openPathPicker(app,{kind:'file',title:caption,...optionalField('workspace', workspace),accept:app.tr('confirm'),extensions,
      confirm:async ([value])=>{current();file=value},
      accepted:()=>run(async active=>{if(row!==active)throw Error(stale);await callback(active,file)})});
  }
  async function reload(part:string){
    links=await load();
    version=context.current();
    selected=Math.max(0,links.findIndex(item=>item.part===part));
    render();
  }
  function render(){
    list.replaceChildren();
    links.forEach((row,i)=>{
      const entry=button(row.title,()=>select(i));
      entry.dataset.part=row.part;
      entry.setAttribute('role','option');
      const status=statuses.get(row.part)??(row.pathMissing?error:authorized(row)?t('已选择本地源','Local source selected'):missing);
      entry.replaceChildren(element('span','',row.title),element('span','',status));
      entry.title=[row.title,status,location(row)].join(' · ');
      list.append(entry);
    });
    select(selected);
  }
  function select(index:number){
    selected=index;
    message.textContent='';
    const row=links[selected];
    for(const [i,node] of Array.from(list.children).entries()){
      node.setAttribute('aria-selected',String(i===index));
      if(node instanceof HTMLElement)node.tabIndex=i===index?0:-1;
    }
    path.textContent=t('位置：','Location: ')+(row?directory(location(row))||row.title:'');
    path.title=row?location(row):'';
    cacheLabel.textContent=row?cache(row):'';
    for(const action of [...actions,locate,bind])action.disabled=!row;
    detach.disabled=!row?.externalReferenceId;
    update.disabled=!row||!!row.pathMissing;
    bind.disabled=open.disabled=!row||!!row.pathMissing;
  }
  list.onkeydown=event=>{
    if(!['ArrowUp','ArrowDown','Home','End'].includes(event.key)||!links.length)return;
    event.preventDefault();
    const index=event.key==='Home'?0:event.key==='End'?links.length-1:selected+(event.key==='ArrowUp'?-1:1);
    select(Math.max(0,Math.min(links.length-1,index)));
    const active=list.children[selected];
    if(active instanceof HTMLElement)active.focus();
  };

  async function updateLink(row:Link,path:string,replace:boolean){
    if(!replace)verify(row,path);
    const data=await context.file(path,extensions);
    current();
    await tools.dispatch({kind:replace?'workbook.replaceLinkedWorkbook':'workbook.refreshLinkedWorkbook',
      part:row.part,path,base64:data.base64});
    context.authorized.set(row.part,path);
    statuses.set(row.part,replace?t('已更改源','Source changed'):t('已更新','Updated'));
    await reload(row.part);
    message.textContent=replace?t('已保留原缓存，可点更新值刷新。','Saved values retained. Choose Update values to refresh.'):'';
  }
  const update=button(t('更新值(U)','Update values'),()=>{
    const row=links[selected],path=row&&authorized(row);
    if(path)void run(active=>updateLink(active,path,false));
    else choose(t('选择要更新的源文件','Choose source to update'),(active,file)=>updateLink(active,file,false));
  });
  const replace=button(t('更改源(N)…','Change source…'),()=>choose(t('更改源','Change source'),(row,file)=>updateLink(row,file,true)));
  const verify=(row:Link,path:string)=>{
    if(path!==location(row))throw Error(t('请选择当前链接的源文件，或先更改源。','Select the linked file or change the source first.'));
  };
  const open=button(t('打开源文件(O)','Open source'),()=>{
    const row=links[selected],path=row&&authorized(row);
    const launch=async(active:Link,file:string)=>{
      verify(active,file);
      await app.openPath(file,workspace);
      dialog.close();dialog.remove();
    };
    if(path)void run(active=>launch(active,path));
    else choose(t('打开源文件','Open source'),launch);
  });
  function confirmBreak(row:Link){
    const warning=element('dialog','sheet-settings sheet-link-warning');
    warning.ariaLabel=t('断开链接','Break link');
    const body=element('div');
    body.append(icon('triangle-alert'),element('p','',t('断开后，引用此源的公式将转换为当前值。请先保存副本。确定要断开链接吗？',
      'Formulas referring to this source will be converted to their current values. Save a copy first. Break link?')));
    const footer=element('div','sheet-settings-actions');
    const dismiss=button(cancel,()=>warning.close());
    footer.append(button(t('断开链接(B)','Break link'),()=>{
      warning.close();
      void run(async active=>{
        if(active!==row||!active.externalReferenceId)throw Error(stale);
        await tools.dispatch({kind:'workbook.removeExternalReference',externalReferenceId:active.externalReferenceId,part:active.part,keepValues:true});
        context.authorized.delete(active.part);statuses.delete(active.part);
        await reload(active.part);
      });
    },undefined,'primary-button'),dismiss);
    warning.onclose=()=>warning.remove();
    warning.append(element('strong','',row.title),body,footer);
    document.body.append(warning);warning.showModal();dismiss.focus();
  }
  const detach=button(t('断开链接(B)','Break link'),()=>{const row=links[selected];if(row&&!busy)confirmBreak(row)});
  const check=button(t('检查状态(C)','Check status'),()=>void run(async row=>{
    const file=authorized(row);
    if(!file){
      statuses.set(row.part,row.pathMissing?error:missing);render();
      message.textContent=t('未选择本地源文件，保留已保存的值。','No local file selected. Saved values retained.');
      return;
    }
    try{
      await invoke(app,'file_inspect',{path:file},workspace);
      current();statuses.set(row.part,t('正常','OK'));render();
    }catch(e){
      current();statuses.set(row.part,error);render();throw e;
    }
  }));
  const actions=[update,replace,open,detach,check];
  buttons.append(...actions);
  const cacheLabel=element('span','muted');
  const locate=button(t('定位引用','Find reference'),()=>void run(async row=>{
    const position=Number(row.externalReferenceId?.split(':').at(-1));
    const n=Number.isInteger(position)?position+1:selected+1;
    const data=await search('['+n+']');
    current();
    const hit=records(data.matches).find(r=>r.formula===true);
    if(!hit){message.textContent=t('未找到直接引用此链接的公式。','No direct formula reference found.');return}
    dialog.close();dialog.remove();
    context.locate(stringValue(hit.sheet),stringValue(hit.ref));
  }));
  const bind=button(t('选择刷新文件','Choose refresh file'),()=>choose(t('选择刷新文件','Choose refresh file'),async(row,path)=>{
    verify(row,path);
    await invoke(app,'file_inspect',{path},workspace);
    current();context.authorized.set(row.part,path);
    statuses.set(row.part,t('已选择本地源','Local source selected'));render();
  }));
  details.append(cacheLabel,locate,bind);

  const preference='xlsx-link-prompt:'+JSON.stringify([workspace,version?.path??version?.id]);
  const prompt=button(t('启动提示(S)…','Startup prompt…'),()=>{
    prompts.hidden=!prompts.hidden;prompt.setAttribute('aria-expanded',String(!prompts.hidden));
  });
  prompt.setAttribute('aria-expanded','false');
  prompts.append(element('strong','',t('启动提示','Startup prompt')),element('div','',t(
    '本机打开编辑链接时的提示。只读取你主动选择的文件。','When opening Edit links on this computer. Only files you select are read.')));
  const options=[
    ['ask',t('由我选择是否更新','Let me choose whether to update')],
    ['saved',t('不显示提示，保留已保存的值','Keep saved values without a prompt')],
    ['remind',t('提醒我选择本地源文件更新','Remind me to select the local source to update')],
  ] as const;
  let initialMode='';
  try{initialMode=localStorage.getItem(preference)??''}catch{/* Storage may be unavailable. */}
  for(const [key,caption] of options){
    const item=element('label'),radio=input(caption,'','radio');
    radio.name='link-prompt';radio.value=key;radio.checked=key===(initialMode||'ask');
    radio.onchange=()=>{
      if(!radio.checked)return;
      try{localStorage.setItem(preference,key);message.textContent=''}
      catch{message.textContent=t('无法保存本机设置','Cannot save local preferences.')}
    };
    item.append(radio,element('span','',caption));prompts.append(item);
  }
  header.append(button(cancel,close,'x'),element('strong','',title));
  footer.append(prompt,button(closeLabel,close));
  dialog.append(header,main,path,details,message,prompts,footer);
  render();
  if(links.length&&initialMode==='remind')message.textContent=t('请选择本地源文件，再更新值。','Select a local source to update values.');
  if(links.length&&initialMode==='ask')message.textContent=t('是否更新链接？关闭窗口会保留已保存的值。','Update links? Close this window to keep saved values.');
  app.popups.closeAll();document.body.append(dialog);dialog.showModal();
  const first=list.children[0];
  if(first instanceof HTMLElement)first.focus();
}
