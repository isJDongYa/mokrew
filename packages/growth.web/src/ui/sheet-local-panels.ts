import { sheetColumn,sheetRange } from '@mokrew/document/sheet-layout';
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
  const beautify=()=>tools.action(['表格美化','Beautify range'],'palette',a=>{
    const range=input(t('美化范围','Format range'),selected()?.range);
    const name=t('配色方案','Palette');
    const palettes=[['125A7C','E4F2FA'],['186749','DBF1E6'],['7C4532','F7E6DA']];
    const scheme=selectField(name,[['0',t('海蓝','Ocean')],['1',t('青绿','Forest')],['2',t('暖棕','Walnut')]]);
    const stripe=input(t('隔行底纹','Banded rows'),'','checkbox');stripe.checked=true;
    const preview=element('table','sheet-table-style-preview');
    const p=localPanel(tools,a,t('表格美化','Beautify range'),t('应用','Apply'),async()=>{
      const b=sheetRange(range.value.trim());
      if(!b||b.sheet||b.end.row-b.start.row>500||b.end.column-b.start.column>255)
        throw new Error(t('请选择本表 501 行、256 列以内的区域','Select up to 501 rows and 256 columns on this sheet'));
      const rgb=(hex:string)=>({kind:'rgb',rgb:'FF'+hex});
      const colors=palettes[Number(scheme.value)]!;
      const style=(row:number,last:number,hex:string,header=false)=>({kind:'sheet.setRangeStyle',sheetId,
        range:sheetColumn(b.start.column)+row+':'+sheetColumn(b.end.column)+last,style:{
          fill:{pattern:'solid',foreground:rgb(hex)},...(header?{font:{bold:true,color:rgb('FFFFFF')}}:{})}});
      const commands:Fields[]=[style(b.start.row,b.start.row,colors[0]!,true)];
      if(b.end.row>b.start.row)commands.push(style(b.start.row+1,b.end.row,'FFFFFF'));
      if(stripe.checked)for(let r=b.start.row+1;r<=b.end.row;r+=2)commands.push(style(r,r,colors[1]!));
      await tools.dispatch({kind:'document.batch',commands});p.close();
    });
    let sequence=0;
    const repaint=async()=>{
      const request=++sequence,b=sheetRange(range.value.trim());
      preview.replaceChildren();
      if(!b||b.sheet)return;
      const grid=await view.sheetData('grid',{sheet:sheetId,rowStart:b.start.row,columnStart:b.start.column,
        rowCount:Math.min(6,b.end.row-b.start.row+1),columnCount:Math.min(4,b.end.column-b.start.column+1)});
      if(request!==sequence)return;
      const [accent,pale]=palettes[Number(scheme.value)]!;
      records(grid.rows).forEach((row,i)=>{
        const tr=preview.insertRow();tr.style.backgroundColor=!i?'#'+accent:stripe.checked&&i%2?'#'+pale:'#fff';
        tr.style.color=i?'#223447':'white';
        for(const c of records(row.cells))tr.insertCell().textContent=stringValue(c.value)||' ';
      });
    };
    p.body.append(field(range.placeholder,range),field(name,scheme),field(stripe.placeholder,stripe),preview,
      element('small','muted',t('设置区域格式，保留原表结构。','Formats cells and retains the existing table structure.')));
    p.body.oninput=()=>tools.app.act(repaint);p.open();tools.app.act(repaint);
  },{disabled});
  const lookup=()=>tools.action(['查找录入','Lookup and fill'],'search',()=>{
    openLookupEntry(tools,sheetId,sheets,pick,read);
  },{disabled});
  return {beautify,watermark,lookup};
}
