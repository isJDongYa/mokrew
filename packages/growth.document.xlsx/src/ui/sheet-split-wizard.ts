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
import type { EditOf, SpreadsheetEdit } from './sheet-workbench.js';
import { readSplitPlan, readSplitSource } from './sheet-action-results.js';
import { itemAt } from '@mokrew/contracts/field-values';
import { button, element, input } from '@mokrew/workbench/ui/elements';
import {gridPickButton} from './sheet-tool-controls.js';
import {smartSplitControls} from './sheet-smart-split.js';
import {fixedWidthPreview,type SplitSourceRow} from './sheet-split-preview.js';
import type {RangePicker} from './sheet-page-setup.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import {sheetRange,sheetAddress} from '@mokrew/document/sheet-layout';

type Fields=Record<string,unknown>;
const previousSeparators=new WeakMap<Workbench,string[]>();
type Source={rows:SplitSourceRow[];rowCount:number};
type Plan={
  rows:{ref:string;fields:{cell:string;token:string;value:string|number|boolean|null;type:string}[]}[];
  rowCount:number;types:string[];outputIndexes:number[];targetDigest:string;
  collisions:string[];collisionCount:number;destination:string;hasFormattedTarget:boolean;
};

function option(label:string,values:string[][],initial:string) {
  const control=element('select');
  control.setAttribute('aria-label',label);
  control.append(...values.map(([key,text])=>new Option(text,key)));
  control.value=initial;
  return control;
}
function choice(label:string,name?:string,checked=false) {
  const control=input(label,'',name?'radio':'checkbox');
  if(name)control.name=name;
  control.checked=checked;
  const field=element('label','sheet-split-choice');
  field.append(control,element('span','',label));
  return {control,field};
}

export function openSplitWizard(app:Workbench,sheetId:string,range:string,smart:boolean,
    read:(query:Fields,signal:AbortSignal)=>Promise<Fields>,apply:(command:SpreadsheetEdit)=>Promise<void>,pick:RangePicker){
  const t=(zh:string,en:string)=>app.language.startsWith('zh')?zh:en;
  const panel=element('div','menu sheet-data-tool sheet-split-wizard');
  const title=element('strong','sheet-split-title');
  const form=element('form');
  const instructions=element('div','sheet-split-instructions');
  const smartControls=smart?smartSplitControls(t,choice,()=>update(),at=>setCuts([...new Set([...offsets(),at])].sort((a,b)=>a-b))):undefined;
  const source=input(t('源范围','Source range'),range);
  const sourceRow=element('div','sheet-split-line-input');
  sourceRow.append(element('strong','',t('预览选定数据','Preview selected data')),source);
  const method=element('div','sheet-split-section');
  const delimited=choice(t('分隔符号','Delimited'),'splitMethod',true);
  const fixed=choice(t('固定宽度','Fixed width'),'splitMethod');
  delimited.field.append(element('span','muted',t('用分隔字符，如逗号或制表符分隔每个字段','Separate fields by commas, tabs, or other characters')));
  fixed.field.append(element('span','muted',t('每列字段加空格对齐','Fields are aligned in columns with spaces')));
  method.append(element('strong','',t('原始数据类型','Original data type')),
    element('span','',t('请选择最合适的文件类型','Choose the file type that best describes your data.')),delimited.field,fixed.field);

  const delimiterPanel=element('div','sheet-split-section sheet-split-delimiters');
  const delimiters=([['\t',t('Tab键','Tab')],[';',t('分号','Semicolon')],[',',t('逗号','Comma')],[' ',t('空格','Space')],['',t('其他','Other')]] as const)
    .map(([sep,label])=>({sep:sep,...choice(label,undefined,sep==='\t')}));
  const other=input(t('自定义分隔符','Custom delimiter'));
  other.placeholder='';
  const custom=itemAt(delimiters,delimiters.length-1);
  custom.field.append(other);
  const qualifier=option(t('文本识别符号','Text qualifier'),[['"','"'],["'","'"],['none',t('无','None')]],'"');
  const qualifierLabel=element('label','sheet-split-choice',t('文本识别符号','Text qualifier'));
  qualifierLabel.append(qualifier);
  const collapse=choice(t('连续分隔符号视为单个处理','Treat consecutive delimiters as one'));
  const delimiterTypes=element('div','sheet-split-section');
  delimiterTypes.append(element('strong','',t('分隔符号','Delimiters')),...delimiters.map(row=>row.field));
  const delimiterFlags=element('div','sheet-split-section');
  delimiterFlags.append(collapse.field,qualifierLabel);
  delimiterPanel.append(delimiterTypes,delimiterFlags);
  const lines=element('div','sheet-split-line-input');
  const cuts=input(t('断点位置','Column breaks'));
  lines.append(element('span','',t('断点位置','Column breaks')),cuts,button(t('清空分列线','Clear breaks'),()=>setCuts([])));
  const formats=element('div','sheet-split-section');
  const types: [string,string][]=[['auto',t('常规','General')],['text',t('文本','Text')],['date',t('日期','Date')],
    ['skip',smart?t('忽略此列（跳过）','Skip this column'):t('不导入此列（跳过）','Do not import column (skip)')],['number',t('数字','Number')],['logical',t('逻辑值','Logical')]];
  const typeControls=types.map(([kind,label])=>({kind:kind,...choice(label,'splitFormat',kind==='auto')}));
  const dateOrder=option(t('日期顺序','Date order'),['YMD','MDY','DMY','YDM','MYD','DYM'].map(v=>[v,v]),'YMD');
  typeControls.find(row=>row.kind==='date')?.field.append(dateOrder);
  const formatOptions=element('div','sheet-split-formats');
  const trailing=choice(t(smart?'按负号追踪负数':'按负号跟踪负数','Trailing minus for negative numbers'),undefined,true);
  formatOptions.append(element('strong','',t(smart?'列数据类型及预览':'列数据类型','Column data format')),...typeControls.slice(0,4).map(row=>row.field));
  const absolute=(address:string)=>address.replace(/^([A-Z]+)([0-9]+)$/u,'=$$$1$$$2');
  const destination=input(t('目标首格','Destination start'),absolute(itemAt(range.split(':'), 0)));
  const output=element('div','sheet-split-line-input');
  output.append(destination,gridPickButton(app,panel,destination,pick,true));
  const options=element('div','sheet-split-section');
  options.append(element('strong','',t(smart?'分列结果显示在':'目标区域','Destination')),output);
  if(!smart)options.append(element('span','',t('“常规”数据格式将数值转换成数字，日期值转换为日期，其余数据则转换成文本。','General converts numeric and date values. Other data remains text.')));
  options.append(trailing.field);
  formats.classList.add('sheet-split-output');
  if(smart)formats.append(options,formatOptions);else formats.append(formatOptions,options);
  const preview=element('div','sheet-data-preview');
  const heading=element('div','sheet-split-line-input');
  heading.append(element('strong','',t(smart?'预览':'数据预览','Data preview')),
    button(t('刷新预览','Refresh preview'),()=>{raw=undefined;void refresh()}));
  const confirmation=element('div','sheet-split-confirm');
  confirmation.setAttribute('role','alertdialog');
  confirmation.setAttribute('aria-modal','true');
  const no=button(t('否','No'),()=>app.popups.close(true));
  const yes=button(t('是','Yes'),()=>void commit(true),undefined,'primary-button');
  const details=element('div','muted');
  const confirmButtons=element('div','sheet-split-actions');
  confirmButtons.append(no,yes);
  confirmation.append(element('strong','',t('目标单元格可能含有数据，继续可能会造成数据丢失，是否继续？','The destination may contain data. Replace existing values?')),details,confirmButtons);
  confirmation.hidden=true;
  const status=element('div','sheet-data-status muted');
  status.setAttribute('role','status');
  const actions=element('div','sheet-split-actions');
  const back=button(t('上一步','Back'),()=>go(step-1));
  const next=button(t('下一步','Next'),()=>go(step+1));
  const done=element('button','',t('完成','Finish'));
  done.type='submit';
  done.setAttribute('aria-label',done.textContent);
  actions.append(button(t('取消','Cancel'),()=>app.popups.close(true)),back,next,done);
  form.append(instructions,method,delimiterPanel,lines,formats,sourceRow,heading,preview,status,actions);
  panel.dataset.smart=String(smart);
  const autoHint=element('span','muted',t('注：点击分列线可以取消分列，再次点击可添加分列','Click a boundary to join columns, then click it again to separate them.'));
  autoHint.hidden=true;
  if(smartControls){
    form.prepend(smartControls.root);
    form.insertBefore(autoHint,status);
    if(actions.firstChild)actions.append(actions.firstChild);
  }
  panel.append(title,form,confirmation);
  panel.setAttribute('role','dialog');
  panel.setAttribute('aria-label',smart?t('智能分列','Smart text to columns'):t('分列','Text to columns'));

  let step=smart?2:1,selected=0,columns:string[]=[],dateOrders:string[]=[];
  let raw:Source|undefined,original='',request:AbortController|undefined;
  let current:{query:Omit<EditOf<'sheet.textToColumns'>,'kind'>;plan:Plan}|undefined,busy=false;
  const normalize=(s:string)=>s.trim().replace(/^=/u,'').replaceAll('$','').toUpperCase();
  const offsets=()=>cuts.value.trim().split(/[,，\s]+/u).filter(Boolean).map(Number);
  function setCuts(values:number[]){
    cuts.value=values.join(',');
    resetTypes();
    void refresh();
  }
  function go(index:number){
    if(index<(smart?2:1)||index>3||busy)return;
    step=index;
    showStep();
    void refresh();
  }
  function showStep(){
    title.textContent=(smart?t('智能分列','Smart text to columns'):t('文本分列向导','Convert text to columns'))+
      t(' - 3 步骤之 '+step,' - Step '+step+' of 3');
    panel.dataset.splitStep=String(step);
    panel.dataset.fixed=String(smartControls?.fixed()??fixed.control.checked);
    if(smartControls){
      title.textContent=step===2?t('智能分列','Smart text to columns'):t('结果设置','Result settings');
      smartControls.root.hidden=step!==2;
      panel.dataset.auto=String(smartControls.automatic());
      instructions.hidden=true;
      autoHint.hidden=step!==2||!smartControls.automatic();
      back.hidden=step===2;
      next.hidden=step===3;
    }
    method.hidden=sourceRow.hidden=step!==1;
    delimiterPanel.hidden=smart||step!==2||fixed.control.checked;
    lines.hidden=smart||step!==2||!fixed.control.checked;
    formats.hidden=step!==3;
    heading.hidden=step===1;
    back.disabled=step===1;
    next.disabled=step===3;
    next.classList.toggle('primary-button',!smart&&step<3);
    done.classList.toggle('primary-button',smart||step===3);
    instructions.textContent=step===1?t('文本分列向导判定您的数据有分隔符。\n若一切设置无误，请单击“下一步”，否则请选择最合适的数据类型。','The wizard detected delimited data. Choose a data type, then click Next.')
      :step===3?t('请设置每列的数据类型。','Set the data type for each column.')
      :fixed.control.checked?t('单击预览添加分列线，拖动分列线调整位置，双击分列线删除。','Click to create a column break, drag to move it or double-click to delete it.')
      :t('请设置分列数据所包含的分隔符号。在预览窗口内可以看到分列的效果。','Select delimiters and check the data preview.');
  }
  function resetTypes(){columns=[];dateOrders=[];selected=0}
  function selectColumn(n:number){
    selected=n;
    for(const row of typeControls)row.control.checked=row.kind===(columns[n]??'auto');
    dateOrder.disabled=columns[n]!=='date';
    dateOrder.value=dateOrders[n]??'YMD';
    for(const cell of preview.querySelectorAll<HTMLElement>('[data-field-index]'))
      cell.classList.toggle('selected',cell.dataset.fieldIndex===String(n));
  }
  function setColumn(n:number,type:string){
    columns[n]=type;
    selectColumn(n);
    void refresh();
  }
  function renderSource(data:Source) {
    const table=element('table');
    for(const row of data.rows){
      const tr=element('tr');
      tr.append(element('th','muted',row.ref.replace(/\D/gu,'')),element('td','',row.text));
      table.append(tr);
    }
    preview.replaceChildren(table);
  }
  function render(plan:Plan){
    const table=element('table');
    columns=plan.types.slice();
    dateOrders=columns.map((_,i)=>dateOrders[i]??'YMD');
    const left=preview.scrollLeft,top=preview.scrollTop;
    if(smartControls&&step===2){
      const labels=element('tr');
      let index=0;
      columns.forEach((_,n)=>{
        if(!smartControls.joined.has(n)||!smartControls.automatic())index++;
        const th=element('th','',smartControls.automatic()&&smartControls.joined.has(n)?'':t('第'+index+'列','Column '+index));
        if(n&&smartControls.automatic()){
          const boundary=button(t('分列线 ','Break ')+n,()=>smartControls.toggle(n));
          boundary.textContent='';
          boundary.setAttribute('aria-pressed',String(!smartControls.joined.has(n)));
          boundary.className='sheet-smart-boundary';
          th.append(boundary);
        }
        labels.append(th);
      });
      table.append(labels);
    }
    if(step===3){
      const labels=element('tr');
      columns.forEach((type,n)=>{
        const label=element('th');
        const select=option(t('目标列 ','Destination field ')+(n+1),types,type);
        select.dataset.dataSplitType=String(n);
        select.onfocus=()=>selectColumn(n);
        select.onchange=()=>setColumn(n,select.value);
        label.dataset.fieldIndex=String(n);
        label.append(select);
        labels.append(label);
      });
      table.append(labels);
    }
    for(const row of plan.rows){
      const tr=element('tr');
      const byIndex=new Map(plan.outputIndexes.map((i,n)=>[i,row.fields[n]] as const));
      columns.forEach((_,n)=>{
        const field=byIndex.get(n);
        const value=field?field.type==='date'?String(field.value).slice(0,10):field.token:'—';
        const td=element('td','',value);
        td.dataset.fieldIndex=String(n);
        if(step===3)td.onclick=()=>selectColumn(n);
        if(step===2&&smartControls?.automatic()&&n){
          td.classList.toggle('joined',smartControls.joined.has(n));
          td.onclick=e=>{if(e.clientX-td.getBoundingClientRect().left<9)smartControls.toggle(n)};
        }
        if(field){td.dataset.dataSplitCell=field.cell;td.dataset.dataSplitKind=field.type}
        tr.append(td);
      });
      table.append(tr);
    }
    preview.replaceChildren(table);
    preview.scrollLeft=left;preview.scrollTop=top;
    if(step===3)selectColumn(Math.min(selected,columns.length-1));
  }

  function invalidate(){
    request?.abort();
    current=undefined;
    confirmation.hidden=true;
    done.disabled=true;
  }
  function showError(error:unknown){
    status.textContent=error instanceof Error?error.message:String(error);
    status.classList.add('error');
  }
  async function refresh(){
    if(busy)return;
    invalidate();
    const {signal}=request=new AbortController();
    const area=normalize(source.value);
    status.classList.remove('error');
    status.textContent='';
    try{
      const bounds=sheetRange(area);
      if(!bounds||bounds.sheet||bounds.start.column!==bounds.end.column)
        throw new Error(t('只能选择单列，请重新选择。','Select a single column.'));
      const base={sheetId,range:area};
      if(original!==area||!raw){
        const data=readSplitSource(await read({view:'textToColumns',previewSource:true,...base},signal));
        if(signal.aborted)return;
        if(original!==area){
          resetTypes();
          const seps=previousSeparators.get(app)??['\t'];
          other.value=seps.find(s=>!delimiters.some(row=>row.sep===s))??'';
          for(const row of delimiters)row.control.checked=row.sep?seps.includes(row.sep):!!other.value;
        }
        original=area;
        raw=data;
      }
      preview.onscroll=null;
      if(step===1)renderSource(raw);
      const breaks=offsets();
      const fixedMode=smartControls?.fixed()??fixed.control.checked;
      if(step===2&&fixedMode&&breaks.every(n=>Number.isInteger(n)&&n>0&&n<=32767))
        fixedWidthPreview(preview,raw.rows,breaks,setCuts,t);
      const selected=delimiters.filter(row=>row.control.checked).map(row=>row.sep||other.value);
      if(!smart&&delimited.control.checked&&selected.some(sep=>Array.from(sep).length!==1||sep===qualifier.value))
        throw new Error(t('请输入一个与文本识别符号不同的分隔符。','Use a single delimiter different from the qualifier.'));
      const target=normalize(destination.value);
      if(!sheetAddress(target))throw new Error(t('请选择输出首格。','Choose the first output cell.'));
      const options=smartControls?.query(raw.rows,breaks,false)??(fixedMode?{breaks}:selected.length?{
        delimiters:selected,qualifier:qualifier.value,collapse:collapse.control.checked,
      }:{breaks:[]});
      const query={...base,destination:target,columns,dateOrders,defaultType:'auto',
        trailingMinus:trailing.control.checked,detectDates:true,reviewFormatted:true,...options};
      const plan=readSplitPlan(await read({view:'textToColumns',...query},signal));
      if(signal.aborted)return;
      let visible=plan;
      if(step===2&&smartControls?.automatic()&&smartControls.joined.size){
        visible=readSplitPlan(await read({view:'textToColumns',...query,...smartControls.query(raw.rows,breaks,true)},signal));
        if(signal.aborted)return;
      }
      if(step===3||step===2&&!fixedMode)render(visible);
      if(smartControls&&step===2){
        columns=plan.types.map((_,n)=>plan.rows.some(row=>/^0\d/u.test(row.fields[n]?.token??''))?'text':'auto');
        dateOrders=columns.map(()=>'YMD');
      }
      current={query,plan};
      const count=plan.collisionCount;

      if(step===3||!status.textContent&&step===2){
        status.textContent=count&&step===3?t('已有值会被覆盖 ','Existing values would be overwritten ')+plan.collisions.join(', ')
          :t('待分列行数 ','Rows to split ')+plan.rowCount;
      }
      done.disabled=false;
    }catch(error){
      if(!signal.aborted)showError(error);
    }
  }
  for(const row of typeControls)row.control.onchange=()=>setColumn(selected,row.kind);
  dateOrder.onchange=()=>{dateOrders[selected]=dateOrder.value;void refresh()};
  function update(){resetTypes();showStep();void refresh()}
  for(const row of [fixed,delimited,collapse,...delimiters])row.control.onchange=update;
  custom.control.onchange=()=>{if(custom.control.checked)other.focus();update()};
  qualifier.onchange=update;
  other.oninput=()=>{custom.control.checked=true;update()};
  cuts.oninput=update;
  source.oninput=()=>{
    const first=itemAt(normalize(source.value).split(':'), 0);
    if(sheetAddress(first))destination.value=absolute(first);
    raw=undefined;
    update();
  };
  destination.oninput=()=>void refresh();
  trailing.control.onchange=()=>void refresh();
  form.onsubmit=event=>{event.preventDefault();void commit(false)};
  async function commit(confirmed:boolean){
    if(!current||done.disabled||busy)return;
    const {query,plan}=current;
    if(!smart&&delimited.control.checked)
      previousSeparators.set(app,delimiters.filter(row=>row.control.checked).map(row=>row.sep||other.value));
    if((plan.collisionCount||plan.hasFormattedTarget)&&!confirmed){
      details.textContent=plan.collisionCount?plan.collisions.join(', '):plan.destination;
      form.inert=true;
      confirmation.hidden=false;
      yes.focus();
      return;
    }
    busy=true;
    form.inert=true;
    done.disabled=yes.disabled=no.disabled=true;
    try{
      await apply({kind:'sheet.textToColumns',...query,targetDigest:plan.targetDigest,allowOverwrite:confirmed});
      if(panel.isConnected)app.popups.close(true);
    }catch(error){
      busy=false;
      form.inert=false;
      yes.disabled=no.disabled=false;
      invalidate();
      raw=undefined;
      showError(error);
    }
  }
  form.onkeydown=event=>{
    if(event.key==='Enter'&&step<3&&!event.isComposing&&!(event.target instanceof HTMLButtonElement)){
      event.preventDefault();
      next.click();
    }
  };
  showStep();
  const width=smart?519:495,height=smart?628:506;
  app.popups.open(new DOMRect(Math.max(8,(innerWidth-width)/2),Math.max(8,(innerHeight-height)/2),0,0),
    panel,true,false,'bottom',()=>request?.abort());
  (smartControls?.autoTab??delimited.control).focus({preventScroll:true});
  void refresh();
}
