import {beautifySheet} from './sheet-beautify.js';
import { button,element,field,input } from './dom.js';
import { object,records,stringValue,type Fields,type OfficeTools } from './office-ribbon.js';
import { openLookupEntry } from './sheet-lookup-entry.js';
import type { RangePicker } from './sheet-page-setup.js';
import type { OfficeView, SheetSelection } from './office-workbench.js';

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
    void apply().catch(e=>{status.textContent=e instanceof Error ? e.message:String(e)}).finally(()=>{action.disabled=!enabled()});
  },undefined,'primary-button');
  const close=()=>tools.app.popups.closeAll();
  const actions=element('div','sheet-settings-actions');
  actions.append(button(tools.label(['取消','Cancel']),close),action);
  panel.append(element('strong','',title),body,status,actions);
  return {panel,body,actions,action,close,status,open:()=>tools.app.popups.open(anchor,panel)};
}

export function selectField(label:string,items:[string,string][],selected?:string){
  const control=element('select');
  control.setAttribute('aria-label',label);
  control.append(...items.map(([key,caption])=>new Option(caption,key)));
  if(selected!==undefined)control.value=selected;
  return control;
}

export function localSheetPanels(view:OfficeView,sheets:Fields[],sheet:Fields,selected:()=>SheetSelection|undefined,disabled:boolean,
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
  const watermark=()=>tools.menu(['水印','Watermark'],'droplet',[
    ...([['保密','Confidential'],['绝密','Top secret'],['严禁复制','Do not copy'],['内部资料','Internal use']] as const).map(([zh,en])=>({
      label:t(zh,en),disabled,run:()=>tools.app.act(()=>updateMark(t(zh,en)))})),
    {label:t('自定义水印','Custom watermark'),disabled,run:()=>{
      const origin=document.querySelector<HTMLElement>('.document-ribbon [aria-label="'+t('水印','Watermark')+'"]');
      if(!origin)return;
      const name=t('水印文字','Watermark text'),value=input(name,stringValue(object(mark?.tree).text));
      const p=localPanel(tools,origin,t('自定义水印','Custom watermark'),t('应用','Apply'),async()=>{await updateMark(value.value);p.close()});
      p.body.append(field(name,value));p.open();value.select();
    }},
    tools.item(['删除水印','Remove watermark'],!disabled&&mark?{kind:'sheet.deleteDrawing',sheetId,drawingId:mark.id}:undefined),
  ]);
  const beautify=()=>beautifySheet(view,sheet,selected,read,disabled);
  const lookup=()=>tools.action(['查找录入','Lookup and fill'],'search',()=>{
    openLookupEntry(tools,sheetId,sheets,pick,read);
  },{disabled});
  return {beautify,watermark,lookup};
}
