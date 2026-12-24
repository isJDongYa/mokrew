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
import type { SingleEdit, SpreadsheetEdit } from './sheet-workbench.js';
import { either, finite, flag, list, nullable, reader, shape, strings, text } from '@mokrew/contracts/response-checks';
import { itemAt, type Fields } from '@mokrew/contracts/field-values';
import { button, element } from '@mokrew/workbench/ui/elements';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Card={rowField:number;columnField:number|null;valueField:number;subtotal:string;values:(string|number|boolean|null)[][];
  destination:string;columns:number;rowCount:number};
type Source={range:string;sourceSheetId:string;sourceTableId:string};

const readRecommendations=reader(shape({
  headers:strings,
  cards:list(shape<Card>({
    rowField:finite,columnField:nullable(finite),valueField:finite,subtotal:text,
    values:list(list(nullable(either(text,finite,flag)))),destination:text,columns:finite,rowCount:finite,
  })),
}), 'pivot recommendations');

export function openTableRecommendations(app:Workbench,host:HTMLElement,source:Source,names:string[],
  read:(request:Fields,signal:AbortSignal)=>Promise<Fields>,apply:(command:SpreadsheetEdit,name:string)=>Promise<void>,
  manual:()=>void){
  const label=(cn:string,en:string)=>app.language.startsWith('zh')?cn:en;
  const dialog=element('dialog','sheet-pivot-recommend');
  const title=label('猜你想要分析','Recommended PivotTables');
  dialog.ariaLabel=title;
  const controller=new AbortController();
  let cards:Card[]=[],headers:string[]=[],offset=0,selected=-1,help=-1,busy=false;
  const close=()=>{if(!busy)dialog.close()};
  const head=element('div','sheet-recommend-head');
  const quit=button(label('关闭','Close'),close,'x');
  head.append(element('strong','',title),quit);
  const layout=element('div','sheet-recommend-cards');
  const status=element('div','sheet-recommend-status',label('正在汇总表格…','Summarizing table…'));
  status.setAttribute('role','status');
  const footer=element('div','sheet-recommend-footer');
  const check=element('input');
  check.type='checkbox';
  const chart=element('label');
  chart.append(check,label('同时生成透视图','Create a PivotChart'));
  const cancel=button(label('取消','Cancel'),close);
  const custom=button(label('自定义','Custom'),()=>{close();manual()});
  const next=button(label('换一组','Next group'),()=>{
    offset=offset+4>=cards.length?0:offset+4;
    selected=-1;
    render();
  });
  next.hidden=true;
  const taken=new Set(names.map(name=>name.toLowerCase()));
  let number=1;
  while(taken.has('sheet'+number))number++;
  const target='Sheet'+number;
  const submit=button(label('插入','Insert'),()=>{
    const card=cards[selected];
    if(busy||!card)return;
    const {rowField,columnField,valueField,subtotal}=card;
    const sheetId='@new:'+target;
    const commands:SingleEdit[]=[{kind:'workbook.addSheet',name:target,position:0},
      {kind:'sheet.createPivotTable',sheetId,name:'',...source,destination:'A3',rowField,columnField,valueField,subtotal}];
    if(check.checked)commands.push({kind:'sheet.createPivotChart',sheetId,cell:'A3',name:caption(card),title:caption(card),
      chartType:'bar',anchor:{kind:'oneCell',width:320,height:204,from:{row:3,column:card.columns+2,rowOffset:0,columnOffset:0}}});
    busy=true;
    for(const control of [quit,next,check,cancel,submit,custom])control.disabled=true;
    layout.inert=true;
    void apply({kind:'document.batch',commands},target).then(()=>dialog.close()).catch((error: unknown)=>{
      if(!dialog.isConnected)return;
      status.textContent=error instanceof Error?error.message:String(error);
      busy=false;
      layout.inert=false;
      for(const control of [quit,next,check,cancel,submit,custom])control.disabled=false;
    });
  },undefined,'primary-button');
  submit.disabled=true;
  footer.append(chart,custom,cancel,next,submit);
  const overlay=element('div','sheet-recommend-detail');
  overlay.hidden=true;
  function caption(card:Card){
    const axes=[headers[card.rowField],...(card.columnField===null?[]:[headers[card.columnField]])].join(label('、',', '));
    const op=card.subtotal==='sum'?label('求和','Sum'):card.subtotal==='average'?label('平均值','Average'):label('计数','Count');
    const value=itemAt(headers, card.valueField);
    return label('按 '+axes+' 统计 '+value+' 的'+op,op+' of '+value+' by '+axes);
  }
  function preview(card:Card){
    const table=element('table');
    for(const [index,values] of card.values.entries()){
      const row=table.insertRow();
      if(index===card.values.length-1&&card.rowCount>card.values.length)row.classList.add('row-truncated');
      for(const [column,value] of values.entries()){
        const cell=row.insertCell();
        cell.textContent=String(value??'');
        cell.title=cell.textContent;
        if(column===5&&card.columns>6)cell.classList.add('column-truncated');
      }
    }
    return table;
  }
  function detail(index:number){
    const card=cards[index];
    if(!card)return;
    help=index;
    overlay.hidden=false;
    layout.inert=footer.inert=true;
    const dismiss=button(label('关闭预览','Close preview'),closeDetail,'x');
    const left=button(label('上一项','Previous'),()=>detail(index-1),'chevron-left');
    const right=button(label('下一项','Next'),()=>detail(index+1),'chevron-right');
    left.disabled=index===offset;
    right.disabled=index+1>=Math.min(cards.length,offset+4);
    const center=element('div');
    center.append(element('strong','',caption(card)),preview(card));
    overlay.replaceChildren(dismiss,left,center,right);
    dismiss.focus();
  }
  function closeDetail(){
    overlay.hidden=true;
    layout.inert=footer.inert=false;
    layout.querySelectorAll<HTMLButtonElement>('.sheet-recommend-expand')[help-offset]?.focus();
    help=-1;
  }
  function render(){
    layout.replaceChildren();
    submit.disabled=selected<0;
    for(let index=offset;index<Math.min(cards.length,offset+4);index++){
      const card=itemAt(cards, index);
      const tile=element('div','sheet-recommend-tile');
      const pick=button(caption(card),()=>{
        const last=layout.querySelector('[aria-pressed=true]');
        last?.setAttribute('aria-pressed','false');
        selected=index;
        pick.setAttribute('aria-pressed','true');
        submit.disabled=false;
      });
      pick.setAttribute('aria-pressed',String(index===selected));
      pick.replaceChildren(element('strong','',caption(card)),preview(card));
      const expand=button(label('放大预览','Zoom preview'),()=>detail(index),'zoom-in','sheet-recommend-expand');
      tile.append(pick,expand);
      layout.append(tile);
    }
  }
  dialog.append(head,layout,status,footer,overlay);
  dialog.oncancel=event=>{
    if(help!==-1){event.preventDefault();closeDetail()}
    else if(busy)event.preventDefault();
  };
  dialog.onclose=()=>{controller.abort();dialog.remove()};
  app.popups.closeAll();
  host.append(dialog);
  dialog.showModal();
  void read({view:'pivotSource',...source},controller.signal).then(data=>{
    if(!dialog.isConnected)return;
    ({headers,cards}=readRecommendations(data));

    status.textContent=String(data.table)+' · '+source.range+' → '+target+'!A3';
    next.hidden=cards.length<=4;
    render();
  }).catch((error: unknown)=>{
    if(!dialog.isConnected)return;
    status.textContent=error instanceof Error?error.message:String(error);
  });
}
