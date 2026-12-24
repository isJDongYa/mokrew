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
import type { PdfEdit } from './pdf-edit.js';
import { type PdfTableCellEdit } from './pdf-edit.js';
import { reader, shape, finite, text, flag, list } from '@mokrew/contracts/response-checks';
import { isBox } from '@mokrew/contracts/pdf-values';
import { numbers, strings, itemAt } from '@mokrew/contracts/field-values';
import {button,element,field,input} from '@mokrew/workbench/ui/elements';
import type { Fields } from '@mokrew/contracts/field-values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';

type Rect=[number,number,number,number];
type Cell={id:string;row:number;column:number;rowSpan:number;columnSpan:number;text:string;
  editable:boolean;rect:Rect;parts:Rect[];confidence:string};
type Grid={id:string;resizable:boolean;rows:number;columns:number;xs:number[];ys:number[];estimated:boolean;cells:Cell[]};
type Review={documentId:string;revision:number;tables:Grid[];width:number;height:number;image:string;warnings:string[]};
const cell=shape<Cell>({id:text,row:finite,column:finite,rowSpan:finite,columnSpan:finite,text,
  editable:flag,rect:isBox,parts:list(isBox),confidence:text});
const grid=shape<Grid>({id:text,resizable:flag,rows:finite,columns:finite,xs:numbers,ys:numbers,estimated:flag,cells:list(cell)});
const readReview=reader(shape<Review>({documentId:text,revision:finite,tables:list(grid),width:finite,height:finite,
  image:text,warnings:strings}),'PDF table review');

export type TableReviewService={
  signal:AbortSignal;
  read(page:number,signal:AbortSignal):Promise<{version:number;content:Fields}>;
  resize(page:number,tableId:string,edges:number[],version:number,signal:AbortSignal):Promise<void>;
  exportTable?(page:number,tableId:string,version:number,signal:AbortSignal):Promise<void>;
  commit(edit:PdfTableCellEdit,revision:number,signal:AbortSignal):Promise<void>;
};

export async function showPdfTableReview(tools:OfficeTools<PdfEdit>,page:number,service:TableReviewService){
  tools.app.popups.closeAll();
  const t=(zh:string,en:string)=>tools.label([zh,en]);
  const {signal}=service;
  const {version,content}=await service.read(page,signal);
  if(signal.aborted)return;
  const {width,height,tables,image,documentId,revision,warnings}=readReview(content);
  const dialog=element('dialog','pdf-table-editor pdf-table-review');
  const title=t('识别并编辑表格','Review and edit table');
  dialog.setAttribute('aria-label',title);
  const heading=element('header','pdf-compose-heading');
  heading.append(element('strong','',title+' · '+t('第 '+page+' 页','Page '+page)),
    button(t('关闭','Close'),()=>dialog.close(),'x'));
  const body=element('div','pdf-table-review-body');
  const paper=element('div','pdf-review-paper');
  paper.style.aspectRatio=width+'/'+height;
  const view=element('img');
  view.alt=t('原页面','Original page');
  view.src='data:image/png;base64,'+image;
  view.draggable=false;
  paper.append(view);
  const side=element('div','pdf-table-review-side');
  const prompt=element('p','muted');
  const select=element('select');
  select.setAttribute('aria-label',t('选择表格','Table'));
  const summary=element('div','pdf-review-summary');
  const chosen=element('div','pdf-review-chosen');
  const edit=input(t('单元格内容','Cell text'));
  const confirmed=input(t('已核对边界和此格内容','I checked the cell and its boundaries'),'','checkbox');
  const alert=element('div','pdf-table-error');
  alert.setAttribute('role','alert');
  const position=element('output','pdf-review-divider');
  const submit=button(t('只修改此格','Apply to this cell'),()=>void commit(),undefined,'primary-button');
  const output=button(t('导出选中表格为 XLSX','Export selected table to XLSX'),async()=>{
    if (busy || signal.aborted || output.disabled || !service.exportTable) return;
    busy=true;update();
    try {await service.exportTable(page,itemAt(tables, tableIndex).id,version,signal)}
    catch(error){
      busy=false;update();
      alert.textContent=error instanceof Error?error.message:String(error);
      return;
    }
    busy=false;update();
  });
  const resize=button(t('应用整列宽度','Apply column widths'),async()=>{
    if(busy||resize.disabled||signal.aborted)return;
    busy=true;update();
    try {
      await service.resize(page,itemAt(tables, tableIndex).id,[...itemAt(drafts, tableIndex)],version,signal);
      if(dialog.open)dialog.close();
    } catch(error){
      busy=false;update();
      alert.textContent=error instanceof Error?error.message:String(error);
    }
  });
  const clear=button(t('恢复推断边界','Reset boundaries'),()=>reset());
  const controls=element('div','pdf-table-actions');
  controls.append(clear,submit);
  const left=element('div','pdf-table-review-sheet');
  left.append(paper);
  body.append(left,side);
  dialog.append(heading,body);
  if(!tables.length){
    side.append(element('p','muted',t('此页没有可复核的表格边界。关闭后可继续选择正文。','No reliable table boundaries on this page. Close to select page text.')));
  }else{
    side.append(prompt,field(t('选择表格','Table'),select),summary,position,chosen,field(t('单元格内容','Cell text'),edit),
      field(t('已核对边界和此格内容','I checked the cell and its boundaries'),confirmed),alert,controls,resize,output);
  }
  const drafts=tables.map(table=>[...table.xs]);
  const targets=new Map<Cell,HTMLButtonElement>();
  const grips:HTMLDivElement[][]=[];
  let tableIndex=0,selected:Cell|undefined,busy=false;
  const pct=(n:number)=>String(n*100)+'%';
  const place=(item:HTMLElement,x:number,y:number,endX:number,endY:number)=>{
    item.style.left=pct(x/width);
    item.style.top=pct((height-endY)/height);
    item.style.width=pct((endX-x)/width);
    item.style.height=pct((endY-y)/height);
  };
  const update=()=>{
    const table=itemAt(tables, tableIndex);
    const blocked=table.cells.some(cell=>targets.get(cell)?.dataset.conflict==='true');
    const editable=!!selected?.editable&&!blocked&&!warnings.length;
    edit.disabled=busy||!editable;
    confirmed.disabled=busy||!editable;
    const changed=table.xs.some((x,i)=>itemAt(drafts, tableIndex)[i]!==x);
    const textChanged=edit.value!==(selected?.text??'');
    const draft=changed||textChanged;
    resize.hidden=!table.resizable;
    resize.disabled=busy||!changed||textChanged||blocked||!!warnings.length;
    output.disabled = !service.exportTable || busy || blocked || draft || !!warnings.length;
    output.title = !service.exportTable
      ? t('导出表格需要安装 XLSX 编辑器。', 'Install the XLSX editor to export a table.')
      : draft ? t('请先确认修改或恢复原边界与文字。','Apply the change or restore the boundaries and text first.'):'';
    clear.disabled=busy;
    select.disabled=busy;
    submit.disabled=busy||!editable||!confirmed.checked||!edit.value.trim()||edit.value===selected?.text;
    alert.textContent=blocked?t('列线越过文字，请重新调整。','A divider crosses text. Adjust it before writing.')
      :warnings.length?t('表格来源不完整，仅供核对。','Some boundaries are uncertain. Review only.')
      :selected&&!editable?t('表头、合并格、表单和非独立正文仅供核对。','Headers, merged cells, widgets and composite text are read-only.'):'';
  };
  function render(index:number,divider?:number){
    const table=itemAt(tables, index),edges=itemAt(drafts, index);
    for(const cell of table.cells){
      const start=cell.column-1,end=start+cell.columnSpan;
      if(divider!==undefined&&divider!==start&&divider!==end)continue;
      const left=edges[start],right=edges[end];
      const node=targets.get(cell);
      if(!node||left===undefined||right===undefined)continue;
      place(node,left,cell.rect[1],right,cell.rect[3]);
      node.dataset.conflict=String(cell.parts.some(rect=>rect[0]<=left||rect[2]>=right));
    }
    for(const [i,handle] of itemAt(grips, index).entries()){
      const x=itemAt(edges, i+1);
      const adjacent=table.cells.filter(c=>c.column===i+2);
      const top=adjacent.length?Math.max(...adjacent.map(c=>c.rect[3])):itemAt(table.ys, 0);
      const bottom=adjacent.length?Math.min(...adjacent.map(c=>c.rect[1])):itemAt(table.ys, table.ys.length-1);
      handle.style.left=pct(x/width);
      handle.style.top=pct((height-top)/height);
      handle.style.height=pct((top-bottom)/height);
      handle.setAttribute('aria-valuenow',String(x));
      handle.setAttribute('aria-valuemin',String(itemAt(edges, i)+1));
      handle.setAttribute('aria-valuemax',String(itemAt(edges, i+2)-1));
    }
  }
  function choose(index:number,cell?:Cell){
    if(busy)return;
    tableIndex=index;
    select.value=String(index);
    const table=itemAt(tables, index);
    prompt.textContent=table.resizable
      ?t('拖动列线后应用整列宽度。原生单元格底色联动，文字位置和跨列标题保持。','Drag a divider and apply the new widths. Cell backgrounds move together. Text and spanning headers stay in place.')
      :t('选择单元格。拖动列线或用方向键核对边界，原页的框线保持不变。','Select a cell. Drag dividers or use arrow keys to review boundaries. Printed lines stay in place.');
    selected=cell;
    confirmed.checked=false;edit.value=cell?.text??'';
    position.textContent='';
    for(const [item,button] of targets)button.setAttribute('aria-pressed',String(item===cell));
    for(const [i,list] of grips.entries())for(const grip of list)grip.hidden=i!==index;
    const merged=table.cells.filter(item=>item.rowSpan>1||item.columnSpan>1).length;
    summary.textContent=t(table.rows+' 行 × '+table.columns+' 列 · '+merged+' 个合并格',
      table.rows+' rows × '+table.columns+' columns · '+merged+' merged')+' · '+
      (table.estimated?t('虚线边界根据文字位置推断，请核对。','Dashed lines are estimated from text. Check the bounds.')
        :t('边界依据原页线框或底色推断。','Boundaries inferred from lines or shading.'));
    chosen.textContent=cell?t('第 '+cell.row+' 行，第 '+cell.column+' 列','Row '+cell.row+', column '+cell.column)+' · '+cell.text
      :t('尚未选择单元格','No cell selected');
    update();
  }
  function reset(){
    drafts[tableIndex]=[...itemAt(tables, tableIndex).xs];
    render(tableIndex);
    position.textContent='';
    confirmed.checked=false;
    update();
  }
  function move(index:number,divider:number,requested:number){
    if(busy||index!==tableIndex)return;
    const edges=itemAt(drafts, index);
    const x=Math.max(itemAt(edges, divider-1)+1,Math.min(itemAt(edges, divider+1)-1,Math.round(requested*10)/10));
    edges[divider]=x;
    render(index,divider);
    position.textContent=t('第 '+divider+' 条列线','Divider '+divider)+' · '+x.toFixed(1)+' pt';
    confirmed.checked=false;
    update();
  }
  for(const [index,table] of tables.entries()){
    select.add(new Option(t('表格 ','Table ')+(index+1)+' · '+table.rows+' × '+table.columns,String(index)));
    for(const cell of table.cells){
      const name=t('表格 '+(index+1)+' 第 '+cell.row+' 行第 '+cell.column+' 列',
        'Table '+(index+1)+' row '+cell.row+' column '+cell.column)+' '+cell.text;
      const hit=button(name,()=>choose(index,cell),undefined,'pdf-review-cell');
      hit.textContent='';
      hit.dataset.estimated=String(cell.confidence!=='geometry');
      hit.dataset.table=String(index+1);hit.dataset.row=String(cell.row);hit.dataset.column=String(cell.column);
      hit.title=name;
      targets.set(cell,hit);paper.append(hit);
    }
    const handles:HTMLDivElement[]=[];
    for(let divider=1;divider<table.columns;divider++){
      const grip=element('div','pdf-review-column');
      grip.setAttribute('role','separator');grip.setAttribute('aria-orientation','vertical');
      grip.setAttribute('aria-label',t('列边线 ','Column divider ')+divider);
      grip.tabIndex=0;
      grip.addEventListener('pointerdown',event=>{
        if(event.button!==0||busy)return;
        event.preventDefault();grip.focus();grip.setPointerCapture(event.pointerId);
      });
      grip.addEventListener('pointermove',event=>{
        if(!grip.hasPointerCapture(event.pointerId))return;
        const box=paper.getBoundingClientRect();
        move(index,divider,(event.clientX-box.left)*width/box.width);
      });
      grip.addEventListener('keydown',event=>{
        if(!['ArrowLeft','ArrowRight'].includes(event.key))return;
        event.preventDefault();
        move(index,divider,itemAt(itemAt(drafts, index), divider)+(event.key==='ArrowLeft'?-1:1)*(event.shiftKey?5:1));
      });
      handles.push(grip);paper.append(grip);
    }
    grips.push(handles);render(index);
  }
  select.onchange=()=>choose(Number(select.value));
  edit.oninput=()=>{confirmed.checked=false;update()};
  edit.onchange=edit.oninput;
  confirmed.onchange=update;
  async function commit(){
    if(busy||submit.disabled||!selected||signal.aborted)return;
    const cell=selected;
    const change:PdfTableCellEdit={operation:'replaceTableCellText',pageNumber:page,documentId,revision,
      tableId:itemAt(tables, tableIndex).id,cellId:cell.id,tableRow:cell.row,tableColumn:cell.column,
      columnEdges:[...itemAt(drafts, tableIndex)],confirmInferred:true,confirmBoundaries:true,text:edit.value};
    busy=true;
    update();
    try{
      await service.commit(change,version,signal);
      if(dialog.open)dialog.close();
    }catch(error){
      busy=false;confirmed.checked=false;update();
      alert.textContent=error instanceof Error?error.message:String(error);
    }
  }
  const close=()=>dialog.close();
  dialog.addEventListener('close',()=>{signal.removeEventListener('abort',close);dialog.remove()},{once:true});
  signal.addEventListener('abort',close,{once:true});
  if(tables.length)choose(0);
  document.body.append(dialog);
  dialog.showModal();
}
