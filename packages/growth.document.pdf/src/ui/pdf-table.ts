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
import { type PdfOperation, type PdfEdit } from './pdf-edit.js';
import { isBox } from '@mokrew/contracts/pdf-values';
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';

export function pdfTableEditor(tools:OfficeTools<PdfEdit>,pageNumber:number,box:number[],point:{x:number;y:number}) {
  const label=(caption:Caption)=>tools.label(caption);
  tools.app.popups.closeAll();
  const dialog=element('dialog','pdf-table-editor');
  const title=label(['插入表格','Insert table']);
  dialog.setAttribute('aria-label',title);
  const settings=element('div','pdf-table-spec');
  const note=element('p','muted',label([
    '写入当前页正文。每格文字与矢量框线分别保存，重开后可逐个修改，不保留行列关系。',
    'Writes native text and vector lines to this page. They remain editable separately. The PDF does not retain a row or column model.',
  ]));
  const grid=element('div','pdf-table-cells');
  const message=element('div','pdf-table-error');
  message.setAttribute('role','alert');
  const values=new Map<string,string>();
  function number(caption:Caption,initial:number,min:number,max:number,integer=false) {
    const text=label(caption);
    const node=input(text,String(Number(initial.toFixed(2))),'number');
    node.step=integer?'1':'any';
    node.min=String(min); node.max=String(max);
    node.required=true;
    settings.append(field(text,node));
    return node;
  }
  if(!isBox(box))return;
  const [left,bottom,right,top]=box;
  const rows=number(['行数','Rows'],2,1,32,true);
  const columns=number(['列数','Columns'],3,1,16,true);
  const x=number(['左侧 X（pt）','Left X (pt)'],Math.max(left,Math.min(point.x,right-216)),left,right);
  const y=number(['顶部 Y（pt）','Top Y (pt)'],Math.min(top,Math.max(point.y,bottom+40)),bottom,top);
  const width=number(['列宽（pt）','Column width (pt)'],Math.min(72,(right-left)/3),12,right-left);
  const height=number(['行高（pt）','Row height (pt)'],20,12,top-bottom);
  const size=number(['字号（pt）','Font (pt)'],10,4,144);
  const cells=new Map<string,HTMLInputElement>();
  const picker=element('details','pdf-table-size');
  const summary=element('summary');
  const matrix=element('div','pdf-table-size-grid');
  const output=element('output');
  const dimension=(n:number,m:number)=>label([n+' 行 × '+m+' 列',n+' rows × '+m+' columns']);
  const tiles:HTMLButtonElement[][]=[];
  const rememberSize=()=>{
    if(rows.checkValidity() && columns.checkValidity())preview(rows.valueAsNumber,columns.valueAsNumber);
  };
  function preview(n:number,m:number) {
    output.textContent=dimension(n,m);
    tiles.forEach((line,i)=>line.forEach((tile,j)=>{
      tile.toggleAttribute('data-selected',i<n && j<m);
    }));
  }
  function choose(n:number,m:number) {
    rows.valueAsNumber=n;
    columns.valueAsNumber=m;
    populate();
    picker.open=false;
    cells.get('1,1')?.focus();
  }
  for(let i=0;i<6;i++){
    const line:HTMLButtonElement[]=[];
    tiles.push(line);
    for(let j=0;j<8;j++){
      const tile=button(dimension(i+1,j+1),()=>choose(i+1,j+1));
      tile.textContent='';
      tile.tabIndex=i===0 && j===0?0:-1;
      tile.addEventListener('focus',()=>preview(i+1,j+1));
      tile.addEventListener('pointerdown',event=>{
        if(tile.hasPointerCapture(event.pointerId))tile.releasePointerCapture(event.pointerId);
      });
      tile.addEventListener('pointerenter',()=>preview(i+1,j+1));
      tile.addEventListener('keydown',event=>{
        const dx=Number(event.key==='ArrowRight')-Number(event.key==='ArrowLeft');
        const dy=Number(event.key==='ArrowDown')-Number(event.key==='ArrowUp');
        if(!dx && !dy)return;
        event.preventDefault();
        event.stopPropagation();
        tiles[i+dy]?.[j+dx]?.focus();
      });
      line.push(tile);
      matrix.append(tile);
    }
  }
  matrix.addEventListener('pointerleave',rememberSize);
  // A drag between cells targets their common ancestor on release.
  matrix.addEventListener('click',event=>{
    if(event.target!==matrix || !event.detail)return;
    const end=document.elementFromPoint(event.clientX,event.clientY);
    if(end instanceof HTMLButtonElement && end.parentElement===matrix)end.click();
  });
  picker.addEventListener('toggle',()=>{if(!picker.open)rememberSize()});
  picker.append(summary,matrix,output);
  function populate() {
    if(!rows.checkValidity() || !columns.checkValidity())return;
    rememberSize();
    summary.textContent=label(['选择行列','Choose table size'])+' · '+dimension(rows.valueAsNumber,columns.valueAsNumber);
    grid.style.gridTemplateColumns='repeat('+columns.value+', minmax(82px, 1fr))';
    grid.replaceChildren();
    cells.clear();
    for(let i=0;i<rows.valueAsNumber;i++)for(let j=0;j<columns.valueAsNumber;j++){
      const key=(i+1)+','+(j+1);
      const cell=input(label(['单元格 ','Cell '])+key,values.get(key)??'');
      cell.placeholder=key;
      cell.addEventListener('input',()=>values.set(key,cell.value));
      cells.set(key,cell);
      grid.append(cell);
    }
  }
  rows.addEventListener('change',populate);
  columns.addEventListener('change',populate);
  populate();
  const dismiss=button(label(['取消','Cancel']),()=>dialog.close());
  const apply=button(label(['写入页面','Insert on page']),()=>tools.app.act(async()=>{
    if(apply.disabled)return;
    for(const control of [rows,columns,x,y,width,height,size])if(!control.reportValidity())return;
    const n=rows.valueAsNumber,m=columns.valueAsNumber;
    const a=x.valueAsNumber,b=y.valueAsNumber,w=width.valueAsNumber,h=height.valueAsNumber,font=size.valueAsNumber;
    const line=.75;
    if (a+m*w>right || b-n*h<bottom || font+4>h){
      message.textContent=label(['表格超出页面或文字超过行高。请调整位置及尺寸。','Adjust the position or dimensions to fit the page and font.']);
      return;
    }
    const edits:PdfOperation[]=[];
    const rule=(x:number,y:number,width:number,height:number)=>edits.push({operation:'addVectorShape',pageNumber,
      shape:'rectangle',x,y,width,height,fillColor:[.12,.15,.19]});
    for(let i=0;i<=n;i++)rule(a,b-i*h-(i===n?0:line),m*w,line);
    for(let j=0;j<=m;j++)rule(a+j*w-(j===m?line:0),b-n*h,line,n*h);
    const measure=element('canvas').getContext('2d');
    if(!measure)return;
    measure.font=font+'px Helvetica, Arial, sans-serif';
    for(let i=0;i<n;i++)for(let j=0;j<m;j++){
      const key=(i+1)+','+(j+1),text=values.get(key);
      if(!text)continue;
      if(measure.measureText(text).width>w-6){
        message.textContent=label(['请加宽列或缩短单元格文字 ','Widen the column or shorten cell '])+key;
        cells.get(key)?.focus();
        return;
      }
      edits.push({operation:'appendText',pageNumber,text,x:a+j*w+3,y:b-(i+.5)*h-font*.34,fontSize:font,color:[.1,.12,.15]});
    }
    apply.disabled=dismiss.disabled=true;
    try {
      await tools.dispatch({operation:'batch',edits});
      dialog.close();
    } catch (error) {
      message.textContent=String(error instanceof Error?error.message:error);
    } finally {apply.disabled=dismiss.disabled=false}
  }),undefined,'primary-button');
  const footer=element('div','pdf-table-actions');
  const tip=element('span','muted',label(['末格按 Tab 转到“写入页面”','Tab in the last cell moves to Insert on page']));
  footer.append(tip,apply,dismiss);
  dialog.addEventListener('keydown',event=>{
    if(!event.isComposing && event.key==='Escape'){
      if(picker.open){
        event.preventDefault();
        event.stopPropagation();
        picker.open=false;
        summary.focus();
        return;
      }
      event.preventDefault();
      event.stopPropagation();
      if(!apply.disabled)dialog.close();
    }
  });
  dialog.addEventListener('cancel',event=>{if(apply.disabled)event.preventDefault()});
  dialog.addEventListener('close',()=>dialog.remove(),{once:true});
  dialog.append(element('h3','',title+' · '+label(['第 ','Page '])+pageNumber+label([' 页',''])),note,picker,settings,grid,message,footer);
  document.body.append(dialog);
  dialog.showModal();
  cells.get('1,1')?.focus();
}
