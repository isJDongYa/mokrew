import { sheetColumn,sheetRange } from '@mokrew/document/sheet-layout';
import { button,element,field,input } from './dom.js';
import { object,records,stringValue,type Fields,type OfficeTools } from './office-ribbon.js';
import type { OfficeView, SheetSelection } from './office-workbench.js';

export function gridValue(cell:Fields):string|number|boolean|null{
  const value=cell.rawValue??cell.value;
  if(cell.textKind==='number'&&value!==''&&value!=null&&Number.isFinite(Number(value)))return Number(value);
  if(cell.textKind==='boolean')return value===true||value===1||/^(1|TRUE)$/iu.test(String(value));
  if(cell.textKind==='date')return stringValue(cell.value);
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

export function localSheetPanels(view:OfficeView,sheets:Fields[],sheet:Fields,selected:()=>SheetSelection|undefined,disabled:boolean){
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
  const lookup=()=>tools.action(['查找录入','Lookup and fill'],'search',anchor=>{
    const names=sheets.map(s=>[stringValue(s.id),stringValue(s.name)] as [string,string]);
    const stages=[t('查找表','Lookup sheet'),t('录入表','Destination sheet')].map((name,i)=>{
      const target=selectField(name,names,sheetId);
      const range=input(name+t('范围',' range'),selected()?.range);
      const key=selectField(name+t('匹配字段',' key'),[]);
      const val=selectField(i?t('录入字段','Output column'):t('返回字段','Return column'),[]);
      const page=element('div','sheet-local-body');
      page.append(field(name,target),field(range.placeholder,range),field(key.ariaLabel!,key),field(val.ariaLabel!,val));
      const refresh=()=>{
        const b=sheetRange(range.value.trim());
        const cols=b&&!b.sheet?Array.from({length:Math.min(64,b.end.column-b.start.column+1)},(_,j)=>b.start.column+j):[];
        for(const c of [key,val])c.replaceChildren(...cols.map(k=>new Option(sheetColumn(k),String(k))));
        val.selectedIndex=cols.length-1;
      };
      refresh();range.oninput=refresh;
      return {page,target,range,key,val};
    });
    const check=(i:number)=>{
      const s=stages[i]!,b=sheetRange(s.range.value.trim());
      if(!b||b.sheet||b.start.row===b.end.row||b.end.column-b.start.column>=64||b.end.row-b.start.row>1000||s.key.value===s.val.value)
        throw new Error(t('请选择含标题、两个不同字段及最多 1000 条记录的区域。','Include headers, two different columns and up to 1000 records.'));
      return {...s,b};
    };
    const load=async(i:number)=>{
      const {target,b,val,key}=check(i);
      const rows:Map<number,unknown>[]=[];
      for(let row=b.start.row+1;row<=b.end.row;row+=64){
        const result=await view.sheetData('grid',{sheet:target.value,rowStart:row,rowCount:Math.min(64,b.end.row-row+1),
          columnStart:b.start.column,columnCount:b.end.column-b.start.column+1});
        for(const line of records(result.rows))rows.push(new Map(records(line.cells).map(c=>[Number(c.column),gridValue(c)])));
      }
      return rows.map((line,j)=>({key:stringValue(line.get(Number(key.value))).trim().toLocaleLowerCase(),
        value:line.get(Number(val.value)),row:b.start.row+1+j}));
    };
    let step=0;
    const next=t('下一步','Next'),finish=t('确认录入','Fill matches');
    const p=localPanel(tools,anchor,t('查找录入','Lookup and fill'),next,async()=>{
      check(step);
      if(!step){step=1;show();return}
      const s=check(1),id=s.target.value,col=sheetColumn(Number(s.val.value));
      if(object(sheets.find(w=>w.id===id)?.protection).sheet)throw new Error(t('录入表受保护','Destination is protected'));
      const values=new Map<string,unknown>();
      for(const {key,value} of await load(0))if(key&&!values.has(key))values.set(key,value);
      const commands=(await load(1)).filter(r=>values.has(r.key)).map(r=>({kind:'sheet.setRange',sheet:id,startCell:col+r.row,values:[[values.get(r.key)??null]]}));
      if(!commands.length)throw new Error(t('没有匹配记录。','No matches.'));
      if(!p.panel.isConnected)return;
      await tools.dispatch({kind:'document.batch',commands});p.close();
    });
    const back=button(t('上一步','Back'),()=>{step=0;show()});
    p.actions.prepend(back);
    const show=()=>{
      p.body.replaceChildren(element('strong','',(step+1)+' / 2'),stages[step]!.page);
      p.status.textContent=t('首行作为标题。重复键取第一条，匹配行覆盖目标值。','Headers in row one. First match replaces the destination value.');
      back.hidden=!step;p.action.textContent=step?finish:next;p.action.ariaLabel=p.action.textContent;
    };
    show();p.open();
  },{disabled});
  return {beautify,watermark,lookup};
}
