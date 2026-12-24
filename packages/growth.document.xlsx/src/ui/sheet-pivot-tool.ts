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
import { finite, flag, list, reader, shape, text } from '@mokrew/contracts/response-checks';
import { isStringList, isSheetList, recordsOf, textFields } from './sheet-inputs.js';
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { sheetAddress, sheetColumn, sheetLimits } from '@mokrew/document/sheet-layout';

type Params=Record<string,unknown>;
type Source={id:string;name:string};
type SourceOptions={
  table?:{id:string;range:string;name:string};
  consolidate?:(target:string)=>void;
};
type PivotField={index:number;label:string;numeric:boolean};
const readFields=reader(list(shape<PivotField>({index:finite,label:text,numeric:flag})), 'pivot source fields');
type PivotPlan={name:string;destination:string;blockers:string[];collisions:string[];
  rows:{cell:string;value:unknown}[][]};

function pivotPlan(input: Params): input is PivotPlan {
  return textFields(input,'name','destination') && isStringList(input.blockers) && isStringList(input.collisions)
    && isSheetList(input.rows) && input.rows.every(row =>
      recordsOf(row, item => typeof item.cell === 'string' && 'value' in item));
}

export function openSheetPivot(app:Workbench,anchor:HTMLElement,sourceSheetId:string,range:string,sheets:Source[],
  read:(query:Params,signal:AbortSignal)=>Promise<Params>,apply:(edit:SpreadsheetEdit)=>Promise<void>,locate:(sheetId:string,cell:string)=>void,chart=false,setup:SourceOptions={}) {
  const local=(zh:string,en:string)=>app.language.startsWith('zh') ? zh : en;
  const panel=element('div','menu form-popover sheet-data-tool sheet-pivot-tool');
  const title=chart ? local('创建透视图','Create PivotChart') : local('数据透视表','PivotTable');
  panel.setAttribute('role','dialog');
  panel.setAttribute('aria-label',title);
  const form=element('form');
  const inputField=(caption:string,value='')=>{
    const control=input(caption,value);
    control.setAttribute('aria-label',caption);
    return {control,field:field(caption,control)};
  };
  const choose=(caption:string)=>{
    const control=element('select');
    control.setAttribute('aria-label',caption);
    return {control,field:field(caption,control)};
  };
  const sheetName=sheets.find(s=>s.id===sourceSheetId)?.name ?? '';
  const qualifier=(/^[A-Za-z_][A-Za-z0-9_.]*$/u.test(sheetName)?sheetName:"'"+sheetName.replaceAll("'","''")+"'")+'!';
  const absolute=range.split(':').map(cell=>cell.replace(/^([A-Z]+)([0-9]+)$/u,'$$$1$$$2')).join(':');
  const source=inputField(local('源范围','Source range'),setup.table?.name??(chart ? qualifier+absolute : range));
  const name=inputField(local('透视表名称','PivotTable name'));
  const sheet=choose(local('目标工作表','Destination sheet'));
  sheet.control.append(...sheets.map(item=>new Option(item.name,item.id)));
  const names=new Set(sheets.map(s=>s.name.toLowerCase()));
  let suffix=1;
  while(names.has('sheet'+suffix))suffix++;
  const addedName='Sheet'+suffix;
  const newTarget='@new:'+addedName;
  const insertSheet=new Option(local('新工作表','New worksheet')+' · '+addedName,newTarget);
  if(setup.table)sheet.control.prepend(insertSheet);
  sheet.control.value=setup.table?newTarget:sourceSheetId;
  const last=sheetAddress(range.split(':').at(-1) ?? 'A1');
  const first=sheetAddress(range.split(':')[0] ?? 'A1');
  const fallback=sheetColumn(Math.min((last?.column ?? 1)+2,sheetLimits.columns))+(first?.row ?? 1);
  const destination=inputField(local('目标首格','Destination start'),setup.table?'A3':fallback);
  const rows=choose(local('行字段','Rows'));
  const columns=choose(local('列字段','Columns'));
  const values=choose(local('值字段','Values'));
  const aggregate=choose(local('值汇总方式','Summarize values by'));
  aggregate.control.append(...([
    ['sum',local('求和','Sum')],['average',local('平均值','Average')],['count',local('非空计数','Count')],
    ['countNums',local('数值计数','Count numbers')],['max',local('最大值','Max')],['min',local('最小值','Min')],
  ]).map(([value,caption])=>new Option(caption,value)));
  const options=element('div','sheet-data-options');
  options.append(source.field,name.field,sheet.field,destination.field,rows.field,columns.field,values.field,aggregate.field);
  const type=choose(local('图表类型','Chart type'));
  const chartTitle=inputField(local('图表标题','Chart title'),local('透视图','PivotChart'));
  if(chart) {
    type.control.append(new Option(local('柱状图','Column'),'bar'),new Option(local('条形图','Bar'),'horizontalBar'),
      new Option(local('折线图','Line'),'line'),new Option(local('饼图','Pie'),'pie'),
      new Option(local('面积图','Area'),'area'),new Option(local('雷达图','Radar'),'radar'));
    options.append(type.field,chartTitle.field);
  }
  const status=element('span','sheet-data-status muted');
  status.setAttribute('role','status');
  const preview=element('div','sheet-data-preview');
  preview.setAttribute('aria-live','polite');
  const actions=element('div','sheet-data-actions');
  const submit=element('button','primary-button',chart ? title : local('创建透视表','Create PivotTable'));
  submit.type='submit';
  submit.disabled=true;
  const reload=button(local('刷新预览','Refresh preview'),()=>void refresh(true));
  actions.append(button(app.tr('close'),()=>app.popups.close(true)),reload,submit);
  form.append(options,preview,status,actions);
  panel.append(element('strong','',title));
  if(setup.consolidate){
    const multi=button(local('使用多重合并计算区域','Multiple consolidation ranges'),()=>{
      if(busy)return;
      app.popups.close();
      setup.consolidate?.(fallback);
    },'table-2','flat-button');
    panel.append(multi);
  }
  panel.append(form);
  let controller:AbortController|undefined;
  let command:SpreadsheetEdit|undefined;
  let busy=false;
  let previousFields:PivotField[]=[];

  function setChoices(fields:PivotField[]) {
    if (JSON.stringify(fields)===JSON.stringify(previousFields)) return;
    const prior=[rows.control.value,columns.control.value,values.control.value];
    const choices=()=>fields.map(item=>new Option(item.label,String(item.index)));
    rows.control.replaceChildren(...choices());
    columns.control.replaceChildren(new Option(local('无','None'),''),...choices());
    values.control.replaceChildren(...choices());
    const row=previousFields.length && fields.some(item=>String(item.index)===prior[0]) ? prior[0] : String(fields[0]?.index ?? 0);
    const value=previousFields.length && fields.some(item=>String(item.index)===prior[2]) ? prior[2]
      : String(fields.find(item=>item.numeric && String(item.index)!==row)?.index ?? fields[1]?.index ?? 1);
    rows.control.value=row ?? '0';
    values.control.value=value ?? '1';
    if (previousFields.length && fields.some(item=>String(item.index)===prior[1])) columns.control.value=prior[1] ?? '';
    previousFields=fields;
  }

  async function refresh(reset:boolean) {
    if (busy) return;
    controller?.abort();
    const job=new AbortController();
    controller=job;
    const text=source.control.value.trim();
    const ref=text.startsWith(qualifier)?text.slice(qualifier.length):text;
    const defined=setup.table?.name.toLowerCase()===text.toLowerCase()?setup.table:undefined;
    const base={sourceSheetId,range:defined?.range??ref.toUpperCase().replaceAll('$','')};
    insertSheet.disabled=!defined;
    if(!defined&&sheet.control.value===newTarget){
      sheet.control.value=sourceSheetId;
      destination.control.value=fallback;
    }
    command=undefined;
    submit.disabled=true;
    preview.replaceChildren();
    status.textContent=local('正在预览…','Preparing preview…');
    try {
      if(reset || !previousFields.length) {
        const fields=readFields((await read({view:'pivotSource',...base},job.signal)).fields);
        if(job.signal.aborted) return;
        setChoices(fields);
      }
      const selectors={...base,...(defined?{sourceTableId:defined.id}:{}),sheetId:sheet.control.value,destination:destination.control.value.trim().toUpperCase(),
        name:name.control.value.trim(),rowField:Number(rows.control.value),columnField:columns.control.value==='' ? null : Number(columns.control.value),
        valueField:Number(values.control.value),subtotal:aggregate.control.value};
      const plan=await read({view:'pivotPlan',...selectors},job.signal);
      if (!pivotPlan(plan)) throw new Error('Invalid PivotTable preview');
      if(job.signal.aborted) return;
      name.control.placeholder=plan.name;
      const table=element('table');
      const body=element('tbody');
      for(const [index,cells] of plan.rows.entries()) {
        const row=element('tr');
        for(const {cell,value} of cells) {
          const entry=element(index===0?'th':'td','',value===null ? '' : String(value));
          entry.dataset.pivotPreviewCell=cell;
          row.append(entry);
        }
        body.append(row);
      }
      table.append(body);
      preview.replaceChildren(table);
      status.textContent=[plan.destination,...plan.blockers,...(plan.collisions.length
        ? [local('已有内容 ','Occupied ')+plan.collisions.join(', ')] : [])].join(' · ');
      if(!plan.collisions.length && !plan.blockers.length) {
        const create:SingleEdit={kind:'sheet.createPivotTable',...selectors};
        const commands:SingleEdit[]=selectors.sheetId===newTarget?[{kind:'workbook.addSheet',name:addedName,position:0},create]:[create];
        const end=sheetAddress(plan.destination.split(':').at(-1)??'');
        const start=sheetAddress(selectors.destination);
        if(chart && start && end) {
          const title=chartTitle.control.value.trim() || plan.name;
          commands.push({
            kind:'sheet.createPivotChart',sheetId:selectors.sheetId,cell:selectors.destination,
            name:title,title,chartType:type.control.value,anchor:{kind:'oneCell',width:300,height:180,
              from:{row:start.row,column:Math.min(sheetLimits.columns,end.column+2),rowOffset:0,columnOffset:0}},
          });
        } else if(chart)return;
        command=commands.length===1?create:{kind:'document.batch',commands};
        submit.disabled=false;
      }
    } catch(error) {
      if (!job.signal.aborted) status.textContent=error instanceof Error ? error.message : String(error);
    }
  }
  form.addEventListener('change',event=>{
    if(event.target===sheet.control) destination.control.value=sheet.control.value===sourceSheetId ? fallback : sheet.control.value===newTarget?'A3':'A1';
    void refresh(event.target===source.control);
  });
  form.addEventListener('submit',event=>{
    event.preventDefault();
    if(!command || busy || submit.disabled) return;
    const edit=command;
    busy=true;
    submit.disabled=true;
    const target=sheet.control.value;
    const cell=destination.control.value.trim().toUpperCase();
    void apply(edit).then(()=>{
      if(!panel.isConnected) return;
      app.popups.close(true);
      locate(target,cell);
    }).catch((error: unknown)=>{
      busy=false;
      submit.disabled=false;
      if(panel.isConnected) status.textContent=error instanceof Error ? error.message : String(error);
    });
  });
  const bounds=anchor.getBoundingClientRect();
  app.popups.open(new DOMRect(Math.max(8,Math.min(bounds.left,innerWidth-680)),bounds.bottom,0,0),
    panel,true,false,'bottom',()=>controller?.abort());
  void refresh(true);
}
