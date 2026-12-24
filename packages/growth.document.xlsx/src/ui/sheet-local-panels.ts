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
import { choiceSelect } from './sheet-inputs.js';
import type { SheetWorkbench, SheetSelection } from './sheet-workbench.js';
import {beautifySheet} from './sheet-beautify.js';
import { button, element, field, icon, input } from '@mokrew/workbench/ui/elements';
import { object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import { openLookupEntry } from './sheet-lookup-entry.js';
import type { RangePicker } from './sheet-page-setup.js';

export function gridValue(cell:Fields):string|number|boolean|null{
  const value=cell.rawValue??cell.value;
  if(cell.textKind==='number'&&value!==''&&value!=null&&Number.isFinite(Number(value)))return Number(value);
  if(cell.textKind==='boolean')return value===true||value===1||/^(1|TRUE)$/iu.test(String(value));
  if(cell.textKind==='date'||cell.textKind==='text')return stringValue(cell.value);
  return typeof value==='string'||typeof value==='number'||typeof value==='boolean'?value:null;
}

export function localPanel(tools:OfficeTools,anchor:HTMLElement,title:string,confirm:string,apply:()=>Promise<void>,enabled=()=>true){
  const panel=element('div','menu form-popover sheet-local-dialog');
  panel.setAttribute('role','dialog');
  panel.setAttribute('aria-label',title);
  const body=element('div','sheet-local-body'),status=element('div','muted');
  status.setAttribute('role','status');
  const action=button(confirm,()=>{
    action.disabled=true;
    void apply().catch((e: unknown)=>{status.textContent=e instanceof Error ? e.message:String(e)}).finally(()=>{action.disabled=!enabled()});
  },undefined,'primary-button');
  const close=()=>tools.app.popups.closeAll();
  const actions=element('div','sheet-settings-actions');
  actions.append(button(tools.label(['取消','Cancel']),close),action);
  panel.append(element('strong','',title),body,status,actions);
  return {panel,body,actions,action,close,status,open:()=>tools.app.popups.open(anchor,panel)};
}

export function selectField<T extends string>(label:string,items:[T,string][],selected?:string){
  const control=element('select');
  control.setAttribute('aria-label',label);
  control.append(...items.map(([key,caption])=>new Option(caption,key)));
  if(selected!==undefined)control.value=selected;
  return choiceSelect(control,items);
}

export function localSheetPanels(view:SheetWorkbench,sheets:Fields[],sheet:Fields,selected:()=>SheetSelection|undefined,disabled:boolean,
  pick:RangePicker,read:(fields:Fields)=>Promise<Fields>){
  const {tools}=view;
  const t=(zh:string,en:string)=>tools.label([zh,en]);
  const sheetId=stringValue(sheet.id);
  const mark=records(sheet.drawings).find(d=>d.name==='Mokrew Watermark');
  const updateMark=(value:string)=>{
    const text=value.trim();
    if(!text||text.length>80)throw new Error(t('请输入 1 至 80 个字符','Enter 1 to 80 characters'));
    return tools.dispatch(mark?{kind:'sheet.setShapeText',sheetId,drawingId:mark.id,text}:
      {kind:'sheet.addWordArt',name:'Mokrew Watermark',sheetId,text,preset:'textSlantUp',color:'#BCC3CC',
        anchor:{kind:'oneCell',from:{row:7,column:3,rowOffset:0,columnOffset:0},width:420,height:144}});
  };
  const watermark=()=>{
    const title=t('水印','Watermark');
    const control=tools.action(['水印','Watermark'],'droplet',origin=>{
      const menu=element('div','menu sheet-watermarks');
      menu.setAttribute('role','menu');
      menu.setAttribute('aria-label',title);
      const item=(label:string,run:()=>void,requiresMark=false)=>{
        const entry=button(label,()=>{tools.app.popups.closeAll();run()});
        entry.setAttribute('role','menuitem');
        entry.disabled=disabled||requiresMark&&!mark;
        return entry;
      };
      const custom=t('自定义水印','Custom watermark'),refresh=t('更新水印','Update watermark');
      const edit=(caption:string)=>{
        const name=t('水印文字','Watermark text');
        const value=input(name,stringValue(object(mark?.tree).text));
        const p=localPanel(tools,origin,caption,t('应用','Apply'),async()=>{
          const next=value.value.trim();
          if(!mark||next!==object(mark.tree).text)await updateMark(next);
          p.close();
        });
        value.maxLength=80;
        p.body.append(field(name,value));p.open();value.select();
      };
      const add=item(custom,()=>edit(custom));
      add.classList.add('sheet-mark-card');
      add.replaceChildren(icon('plus'),element('span','',t('点击添加','Add')));
      const presets=element('div','sheet-mark-presets');
      for(const [zh,en] of [['保密','Confidential'],['绝密','Top secret'],['严禁复制','Do not copy'],['内部资料','Internal use']] as const){
        const text=t(zh,en);
        const card=item(text,()=>{
          if(!mark||object(mark.tree).text!==text)tools.app.act(()=>updateMark(text));
        });
        card.classList.add('sheet-mark-card');
        card.setAttribute('role','menuitemradio');
        card.setAttribute('aria-checked',String(Boolean(mark)&&object(mark?.tree).text===text));
        card.replaceChildren(element('span','sheet-mark-text',text));
        presets.append(card);
      }
      menu.append(element('strong','',custom),add,element('strong','',t('预设水印','Preset watermarks')),presets,
        element('hr','menu-separator'),item(refresh,()=>edit(refresh),true),
        item(t('删除水印','Remove watermark'),()=>tools.app.act(()=>tools.dispatch({
          kind:'sheet.deleteDrawing',sheetId,drawingId:mark?.id,
        })),true));
      menu.addEventListener('keydown',event=>{
        const delta=['ArrowDown','ArrowRight'].includes(event.key)?1:['ArrowUp','ArrowLeft'].includes(event.key)?-1:0;
        if(!delta && event.key!=='Home' && event.key!=='End')return;
        event.preventDefault();
        const entries=[...menu.querySelectorAll<HTMLButtonElement>('button:not(:disabled)')];
        const i=entries.findIndex(item=>item===document.activeElement);
        const next=event.key==='Home'?0:event.key==='End'?entries.length-1:(i+delta+entries.length)%entries.length;
        entries[next]?.focus();
      });
      origin.setAttribute('aria-expanded','true');
      tools.app.popups.open(origin,menu,true,false,'bottom',()=>origin.setAttribute('aria-expanded','false'));
    },{disabled});
    control.setAttribute('aria-haspopup','menu');
    control.setAttribute('aria-expanded','false');
    const arrow=icon('chevron-down');arrow.classList.add('office-menu-arrow');control.append(arrow);
    return control;
  };
  const beautify=(automatic=false)=>beautifySheet(view,sheet,selected,read,disabled,automatic);
  const lookup=()=>tools.action(['查找录入','Lookup and fill'],'search',()=>{
    openLookupEntry(tools,sheetId,sheets,pick,read);
  },{disabled});
  return {beautify,watermark,lookup};
}
