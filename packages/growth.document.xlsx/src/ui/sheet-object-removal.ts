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
import type { SingleEdit, SheetTools, SheetSelection } from './sheet-workbench.js';
import { isRemovalPlan } from './sheet-action-results.js';

import { button, element, input, type MenuAction } from '@mokrew/workbench/ui/elements';
import type { Fields } from '@mokrew/contracts/field-values';

export function formControlDeletion(sheetId:string|undefined,control:Fields,locked:boolean) {
  if(!sheetId || locked || control.readOnly || typeof control.id!=='string' || !control.kind)return;
  return {kind:'sheet.deleteFormControl' as const,sheetId,controlId:control.id};
}

type Category='picture'|'cellImage'|'shape'|'textbox'|'attachment'|'ole'|'other';
type Item={id:string;name:string;cell?:string;media?:string;category:Category;protected?:string;clearFallback?:boolean};
type Snapshot={items:Item[];expected:Fields};
const available=(item:Item)=>!item.protected&&['picture','cellImage','shape','textbox','attachment'].includes(item.category);
export function objectRemovalPlan(sheetId:string,snapshot:Snapshot,ids:Set<string>,clearFallback=false){
  const commands:SingleEdit[]=[],media=new Set<string>();
  let count=0;
  for(const item of snapshot.items){
    if(!available(item)||!ids.has(item.id))continue;
    if(item.category==='cellImage'){
      if(!item.cell)throw new TypeError('Missing worksheet image cell');
      commands.push({kind:'sheet.setRichValue',sheetId,cell:item.cell,richValue:null});
      if(clearFallback&&item.clearFallback)
        commands.push({kind:'sheet.setCell',sheet:sheetId,cell:item.cell,value:null});
    }else commands.push({kind:'sheet.deleteDrawing',sheetId,drawingId:item.id,
      ...(item.category==='attachment'&&{deleteAttachment:true})});
    if(item.media)media.add(item.media);
    count++;
  }
  return {commands,count,media:media.size};
}

export function sheetObjectRemoval(tools:SheetTools,selected:()=>SheetSelection|undefined,
  read:(request:Fields)=>Promise<Fields>,batch:(commands:SingleEdit[])=>Promise<void>,
  preset:'all'|'pictures-and-text'='all'):MenuAction{
  const t=(zh:string,en:string)=>tools.label([zh,en]);
  const label=preset==='pictures-and-text'?t('删除图片及文本框','Delete pictures and text boxes'):
    t('删除图片、文本框及其他对象','Delete pictures, text boxes and other objects');
  return {label,run:()=>tools.app.act(async()=>{
    const selection=selected();
    if(!selection)throw new Error(t('请选择对象所在的区域','Select a cell range'));
    const sheetId=selection.sheet,ranges=selection.ranges?.length?[...selection.ranges]:[selection.range];
    const query={view:'sheet-removable-objects',sheetId,ranges};
    const snapshot=await read(query);
    if(!isRemovalPlan(snapshot))throw new Error(t('无法读取对象','Could not read objects'));
    const dialog=element('dialog','sheet-settings sheet-local-dialog');
    const title=t('删除对象','Delete objects');
    dialog.setAttribute('aria-label',title);dialog.style.inlineSize='min(510px,94vw)';
    const body=element('div','sheet-local-body'),group=element('div'),list=element('div');
    group.style.display='flex';group.style.flexWrap='wrap';group.style.gap='10px';
    list.style.maxHeight='34vh';list.style.overflowY='auto';
    const status=element('div','muted');status.setAttribute('role','status');status.style.overflowWrap='anywhere';
    const footer=element('div','sheet-settings-actions');
    const cancel=button(tools.app.tr('cancel'),()=>dialog.close());
    const apply=button(tools.app.tr('confirm'),()=>void submit(),undefined,'primary-button');
    const caption:Record<Category,string>={
      picture:t('图片','Pictures'),cellImage:t('单元格图片','In-cell picture'),shape:t('形状','Shapes'),
      attachment:t('本地附件','Local attachments'),textbox:t('文本框','Text boxes'),ole:t('OLE 对象及控件','OLE objects and controls'),other:t('其他对象','Other objects'),
    };
    const reasons:Record<string,string>={
      embedded:t('保留，不执行嵌入内容','Preserved without running embedded content'),
      locked:t('受保护','Protected'),unsupported:t('暂不支持删除','Removal unavailable'),unavailable:t('图片源不可用','Unavailable image source'),
    };
    const checkbox=(host:HTMLElement,caption:string,checked:boolean)=>{
      const label=element('label'),box=input(caption,'','checkbox');box.checked=checked;
      label.style.display='flex';label.style.gap='6px';label.style.alignItems='center';
      const text=element('span','',caption);text.style.overflowWrap='anywhere';
      label.append(box,text);host.append(label);return box;
    };
    const cells=snapshot.items.map(item=>{
      const reason=item.protected?' · '+(reasons[item.protected]??reasons.unsupported):'';
      const captionText=[item.cell,caption[item.category],item.name].filter(Boolean).join(' · ')+reason;
      const marked=available(item)&&item.category!=='attachment'&&(preset==='all'||item.category!=='shape');
      const box=checkbox(list,captionText,marked);box.disabled=!available(item);
      return {box,item};
    });
    const groups=(['picture','ole','shape','textbox','attachment'] as const)
      .filter(type=>type!=='attachment'||cells.some(({item})=>item.category==='attachment')).map(type=>{
      const members=cells.filter(({item})=>item.category===type||type==='picture'&&item.category==='cellImage');
      const box=checkbox(group,caption[type]+' ('+members.length+')',false);
      const editable=members.filter(({box})=>!box.disabled);
      box.disabled=!editable.length;
      box.onchange=()=>{for(const member of editable)member.box.checked=box.checked;refresh()};
      return {box,editable};
    });
    const hint=element('small','muted',t('按对象左上角所在单元格筛选','Filter by the top-left anchor')+' · '+ranges.join('、'));
    hint.style.overflowWrap='anywhere';body.append(hint,group,list);
    const clear=cells.some(({item})=>item.clearFallback&&available(item))?
      checkbox(body,t('同时清除单元格图片的 #VALUE! 占位值','Also clear the #VALUE! fallback of in-cell pictures'),false):undefined;
    if(cells.some(({item})=>item.category==='attachment'))body.append(element('small','muted',
      t('勾选本地附件将同时删除文件及预览图。其他对象仍在使用的资源会保留。','Selecting an attachment removes its file and preview. Shared resources are retained.')));
    if(cells.some(({item})=>item.category==='ole'))body.append(element('small','muted',
      t('其他 OLE 对象和控件将保留，不打开、不运行。','OLE objects and controls are preserved and never opened or run.')));
    const chosen=()=>objectRemovalPlan(sheetId,snapshot,
      new Set(cells.filter(({box})=>box.checked).map(({item})=>item.id)),clear?.checked);
    let busy=false;
    function refresh(){
      for(const {box,editable} of groups){
        const count=editable.filter(m=>m.box.checked).length;
        box.checked=count>0&&count===editable.length;box.indeterminate=count>0&&!box.checked;
      }
      const plan=chosen();
      if(clear)clear.disabled=!cells.some(({item,box})=>box.checked&&item.clearFallback);
      apply.disabled=!plan.count||plan.commands.length>1000;
      status.textContent=!cells.length?t('选区内没有对象','No objects in the selection'):
        plan.commands.length>1000?t('超过单次 1000 条编辑的限制，请缩小选区','Select fewer objects to stay within 1,000 edits'):
        t('将删除','To remove')+' '+plan.count+' / '+cells.length+' · '+t('涉及图片资源','Distinct picture resources')+' '+plan.media;
    }
    async function submit(){
      const plan=chosen();
      if(!plan.count||busy||plan.commands.length>1000)return;
      busy=true;body.inert=true;apply.disabled=cancel.disabled=true;
      try{
        await read({...query,expected:snapshot.expected});
        if(dialog.open){await batch(plan.commands);dialog.close()}
      }catch(e){status.textContent=e instanceof Error?e.message:String(e)}
      finally{busy=false;body.inert=false;apply.disabled=cancel.disabled=false}
    }
    list.onchange=refresh;clear?.addEventListener('change',refresh);refresh();
    footer.append(cancel,apply);dialog.append(element('strong','',title),body,status,footer);
    dialog.oncancel=event=>{if(busy)event.preventDefault()};
    dialog.onclose=()=>dialog.remove();document.body.append(dialog);dialog.showModal();
  })};
}
