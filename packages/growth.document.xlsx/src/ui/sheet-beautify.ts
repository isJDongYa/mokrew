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
import type { SingleEdit, SourceCommand, SheetWorkbench, SheetSelection } from './sheet-workbench.js';
import {sheetColumn,sheetRange} from '@mokrew/document/sheet-layout';
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import { itemAt, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';

const palettes=[
  ['黑色','Black','303640','E9EBEF'],['海蓝','Ocean','125A7C','E4F2FA'],['橙色','Orange','C24A12','FDE7D6'],
  ['青绿','Forest','186749','DBF1E6'],['天蓝','Blue','1279B3','DEEFFA'],['紫色','Purple','793898','F1E3F8'],
  ['草绿','Green','4A7622','EEF6DC'],['暖棕','Walnut','7C4532','F7E6DA'],
] as const;
const templates=[
  ['深色表头','Dark header',0,true],['浅色表头','Light header',1,true],
  ['简约','Simple',2,false],['隔行底纹','Banded rows',2,true],
  ['纯色表头','Solid header',0,false],['淡色表头','Tinted header',1,false],
] as const;
const spacing=[
  ['适中','Normal',18,14],['紧凑','Compact',15,11],['宽松','Relaxed',24,19],['适屏','Fit to width',19,0],
] as const;
type Draft={palette:number;style:number;panel?:HTMLElement;sheet?:string;refresh?:(automatic?:boolean)=>void};
const drafts=new WeakMap<HTMLElement,Draft>();
type Area=NonNullable<ReturnType<typeof sheetRange>>;

export function beautifySheet(view:SheetWorkbench,sheet:Fields,selected:()=>SheetSelection|undefined,
  read:(fields:Fields)=>Promise<Fields>,disabled:boolean,automatic=false){
  const {tools}=view;
  const t=(zh:string,en:string)=>tools.label([zh,en]);
  return tools.action(automatic?['自动排版并打开','Autoformat and open']:['表格美化','Beautify range'],automatic?'wand-sparkles':'palette',anchor=>{
    const workspace=(anchor.closest('.document-pane')??document).querySelector<HTMLElement>('.office-workspace');
    const origin=selected();
    if(!workspace||!origin)return;
    const sheetId=origin.sheet;
    const draft:Draft=drafts.get(workspace)??{palette:1,style:0};
    drafts.set(workspace,draft);
    if(draft.panel?.isConnected&&draft.sheet===sheetId){
      draft.refresh?.(automatic);
      draft.panel.focus();
      return;
    }
    draft.panel?.remove();
    const panel=element('aside','sheet-beautify-pane');
    panel.setAttribute('aria-label',t('美化助手','Table design'));
    panel.tabIndex=-1;
    draft.panel=panel;
    draft.sheet=sheetId;
    let request=0,busy=false,layout=-1,revision:number|undefined;
    let cells:string[][]=[];
    // Explicit autoformat may include a single merged title spanning the same columns.
    // A manually entered range always limits the edit to the entered cells.
    let headingRow=0;
    const native=object(sheet.view);
    let gridlines=native.showGridLines!==false;
    const close=()=>{
      if(busy)return;
      request++;
      panel.remove();
      delete draft.panel;
      delete draft.refresh;
    };
    const head=element('header','office-side-title');
    head.append(element('strong','',panel.ariaLabel??''),button(t('关闭','Close'),close,'x'));
    const body=element('div','sheet-beautify-body');
    const range=input(t('美化范围','Format range'),origin.range);
    const live=button(t('使用当前选区','Use selection'),()=>{const active=selected();if(active)void load(active)},'scan');
    const row=element('div','sheet-beautify-row');
    row.append(field(range.placeholder,range),live);
    const line=element('div','sheet-beautify-row');
    const grid=input(t('网格线','Gridlines'),'','checkbox');
    grid.checked=gridlines;
    line.append(element('strong','',t('表格排版方式','Table layout')),field(grid.placeholder,grid));
    const modes=element('div','sheet-beautify-layouts');
    const colors=element('div','sheet-beautify-colors');
    const styles=element('div','sheet-beautify-styles');
    const stripe=input(t('隔行底纹','Banded rows'),'','checkbox');
    stripe.checked=itemAt(templates, draft.style)[3];
    const preview=element('table','sheet-beautify-preview');
    preview.setAttribute('aria-label',t('样式预览','Style preview'));
    const status=element('output','sheet-beautify-status');
    status.setAttribute('role','status');
    const cancel=button(t('取消','Cancel'),close);
    const apply=button(t('应用','Apply'),()=>void write(),undefined,'primary-button');
    const actions=element('div','sheet-settings-actions');
    actions.append(cancel,apply);
    const note=element('small','muted',t('点击样式立即应用。调整排版会改变所在整行、整列的尺寸。','Click a style to apply it. Layout changes resize entire rows and columns.'));
    body.append(row,line,modes,colors,styles,field(stripe.placeholder,stripe),preview,note);
    panel.append(head,body,status,actions);
    workspace.append(panel);
    const stale=()=>new Error(t('工作表或数据已更改，请重新选择区域。','The sheet or data changed. Select the range again.'));
    function validArea(){
      const b=sheetRange(range.value.trim());
      if(!b||b.sheet||b.end.row-b.start.row>500||b.end.column-b.start.column>255)
        throw Error(t('请选择本表 501 行、256 列以内的区域','Select up to 501 rows and 256 columns on this sheet'));
      return b;
    }
    function check(){
      const selection=selected();
      if(!panel.isConnected||!selection||selection.sheet!==sheetId)throw stale();
      return view.localData.current()?.revision;
    }
    function previewStyle(){
      const [,,accent,pale]=itemAt(palettes, draft.palette);
      const header=itemAt(templates, draft.style)[2];
      panel.style.setProperty('--beauty-accent','#'+accent);
      panel.style.setProperty('--beauty-pale','#'+pale);
      for(const item of colors.querySelectorAll('button'))item.setAttribute('aria-pressed',String(Number(item.dataset.color)===draft.palette));
      for(const item of modes.querySelectorAll('button'))item.setAttribute('aria-pressed',String(Number(item.dataset.layout)===layout));
      for(const item of styles.querySelectorAll('button'))item.setAttribute('aria-pressed',String(Number(item.dataset.style)===draft.style));
      preview.dataset.header=String(header);
      preview.toggleAttribute('data-gridlines',grid.checked);
      preview.toggleAttribute('data-striped',stripe.checked);
      preview.style.setProperty('--beauty-row',(spacing[layout]?.[2]??17)+'px');
      preview.replaceChildren();
      for(const line of cells){
        const tr=preview.insertRow();
        for(const value of line){const td=tr.insertCell();td.textContent=value||' ';td.title=value}
      }
    }
    async function load(active?:SheetSelection,format=false){
      headingRow=0;
      const serial=++request;
      revision=undefined;
      cells=[];
      preview.replaceChildren();
      apply.disabled=true;
      status.textContent=t('正在预览…','Loading preview…');
      try{
        const expected=check();
        if(active){
          if((active.ranges?.length??1)>1)throw Error(t('请选择一个连续区域','Select a continuous range'));
          const suggested=active.range.includes(':')?{}:await read({view:'selection-region',sheet:sheetId,cell:active.cell,ranges:[active.range]});
          if(serial!==request)return;
          range.value=stringValue(suggested.expanded??suggested.range)||active.range;
        }
        const b=validArea();
        if(format&&active&&!active.range.includes(':')&&b.start.row>1){
          const heading=records(sheet.merges).find(m=>m.startColumn===b.start.column&&m.endColumn===b.end.column&&
            m.startRow===m.endRow&&Number(m.startRow)<b.start.row&&Number(m.startRow)>=b.start.row-2);
          if(heading){
            const top=Number(heading.startRow);
            const preceding=await read({view:'grid',sheet:sheetId,rowStart:top,columnStart:b.start.column,
              rowCount:b.start.row-top,columnCount:b.end.column-b.start.column+1});
            if(serial!==request)return;
            const content=records(preceding.rows).flatMap(r=>records(r.cells)).filter(c=>c.formula||c.value!=null&&c.value!=='');
            if(content.length===1&&content[0]?.ref===sheetColumn(b.start.column)+top&&typeof content[0].value==='string')headingRow=top;
          }
        }
        const source=await read({view:'grid',sheet:sheetId,rowStart:b.start.row,columnStart:b.start.column,
          rowCount:Math.min(6,b.end.row-b.start.row+1),columnCount:Math.min(4,b.end.column-b.start.column+1)});
        if(serial!==request)return;
        if(expected===undefined||expected!==check())throw stale();
        revision=expected;
        cells=records(source.rows).map(row=>records(row.cells).map(cell=>stringValue(cell.value)));
        previewStyle();
        status.textContent=t('预览','Preview')+' · '+range.value;
        apply.disabled=false;
        if(format)await write();
      }catch(error){if(serial===request)status.textContent=error instanceof Error?error.message:String(error)}
    }
    function presentation(b:Area){
      const [,,accent,pale]=itemAt(palettes, draft.palette);
      const header=itemAt(templates, draft.style)[2];
      const rgb=(hex:string)=>({kind:'rgb' as const,rgb:'FF'+hex});
      const style=(row:number,last:number,hex:string,font?:string):SourceCommand<'sheet.setRangeStyle'>=>({kind:'sheet.setRangeStyle',sheetId,
        range:sheetColumn(b.start.column)+row+':'+sheetColumn(b.end.column)+last,style:{
          fill:{pattern:'solid',foreground:rgb(hex)},...(font?{font:{bold:true,color:rgb(font)}}:{})}});
      const commands:SingleEdit[]=[style(b.start.row,b.start.row,header===0?accent:header===1?pale:'FFFFFF',header===0?'FFFFFF':accent)];
      if(headingRow)commands.push(style(headingRow,headingRow,accent,'FFFFFF'));
      if(b.end.row>b.start.row)commands.push(style(b.start.row+1,b.end.row,'FFFFFF'));
      if(stripe.checked)for(let r=b.start.row+1;r<=b.end.row;r+=2)commands.push(style(r,r,pale));
      const size=spacing[layout];
      if(size){
        const available=workspace?.querySelector<HTMLElement>('.worksheet-scroll')?.clientWidth||640;
        const width=size[3]||Math.max(3,Math.min(100,Math.floor(((available-50)/(b.end.column-b.start.column+1)-5)/7)));
        commands.push({kind:'sheet.setColumnProperties',sheetId,min:b.start.column,max:b.end.column,width,bestFit:false});
        for(let row=b.start.row;row<=b.end.row;row++)commands.push({kind:'sheet.setRowProperties',sheetId,row,height:size[2]});
      }
      if(grid.checked!==gridlines)commands.push({kind:'sheet.setViewState',sheetId,
        workbookViewId:Number(native.workbookViewId??0),showGridLines:grid.checked});
      return commands;
    }
    async function write(){
      if(busy||apply.disabled)return;
      busy=true;
      body.inert=apply.disabled=cancel.disabled=true;
      try{
        if(revision===undefined||revision!==check())throw stale();
        await tools.dispatch({kind:'document.batch',commands:presentation(validArea())});
        gridlines=grid.checked;
        revision=check();
        status.textContent=t('样式应用成功','Style applied')+' · '+range.value+
          (headingRow?t('，含标题行 ',' with title row ')+headingRow:'');
      }catch(error){
        revision=undefined;
        status.textContent=error instanceof Error?error.message:String(error);
      }finally{
        busy=false;
        body.inert=cancel.disabled=false;
        apply.disabled=revision===undefined;
      }
    }
    for(const [i,[zh,en]] of palettes.entries()){
      const chip=button(t(zh,en),()=>{draft.palette=i;previewStyle()});
      chip.title=chip.ariaLabel??'';chip.style.backgroundColor='#'+itemAt(palettes, i)[2];chip.dataset.color=String(i);
      colors.append(chip);
    }
    for(const [i,[zh,en]] of spacing.entries()){
      const item=button(t(zh,en),()=>{layout=layout===i?-1:i;previewStyle()});
      item.dataset.layout=String(i);
      modes.append(item);
    }
    for(const [i,[zh,en,header,banded]] of templates.entries()){
      const choose=()=>{draft.style=i;stripe.checked=banded;previewStyle()};
      const tile=button(t('应用','Apply')+' · '+t(zh,en),()=>{choose();void write()});
      tile.title=tile.ariaLabel??'';tile.dataset.style=String(i);tile.dataset.header=String(header);tile.toggleAttribute('data-striped',banded);
      const sample=element('table');sample.setAttribute('aria-hidden','true');
      for(let r=0;r<4;r++){const row=sample.insertRow();for(let c=0;c<4;c++)row.insertCell().append(element('i'))}
      tile.replaceChildren(sample);
      styles.append(tile);
    }
    stripe.onchange=grid.onchange=previewStyle;
    range.oninput=()=>void load();
    panel.onkeydown=event=>{if(event.key==='Escape'){event.preventDefault();event.stopPropagation();close()}};
    draft.refresh=format=>{
      if(busy)return;
      if(format)void load(selected(),true);
      else if(revision!==view.localData.current()?.revision)void load();
    };
    previewStyle();
    void load(origin,automatic);
  },{disabled,compact:automatic});
}
