import { button, element, field, input } from './dom.js';
import type { Workbench } from './web.js';
import { sheetAddress, sheetColumn, sheetLimits } from '@mokrew/document/sheet-layout';

type Params=Record<string,unknown>;
type Source={id:string;name:string};
type PivotField={index:number;label:string;numeric:boolean};
type PivotPlan={name:string;destination:string;blockers:string[];collisions:string[];
  rows:{cell:string;value:unknown}[][]};

export function openSheetPivot(app:Workbench,anchor:HTMLElement,sourceSheetId:string,range:string,sheets:Source[],
  read:(query:Params,signal:AbortSignal)=>Promise<Params>,apply:(edit:Params)=>Promise<void>,locate:(sheetId:string,cell:string)=>void) {
  const local=(zh:string,en:string)=>app.language.startsWith('zh') ? zh : en;
  const panel=element('div','menu form-popover sheet-data-tool sheet-pivot-tool');
  const title=local('数据透视表','PivotTable');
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
  const source=inputField(local('源范围','Source range'),range);
  const name=inputField(local('透视表名称','PivotTable name'));
  const sheet=choose(local('目标工作表','Destination sheet'));
  sheet.control.append(...sheets.map(item=>new Option(item.name,item.id)));
  sheet.control.value=sourceSheetId;
  const last=sheetAddress(range.split(':').at(-1) ?? 'A1');
  const first=sheetAddress(range.split(':')[0] ?? 'A1');
  const fallback=sheetColumn(Math.min((last?.column ?? 1)+2,sheetLimits.columns))+(first?.row ?? 1);
  const destination=inputField(local('目标首格','Destination start'),fallback);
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
  const status=element('span','sheet-data-status muted');
  status.setAttribute('role','status');
  const preview=element('div','sheet-data-preview');
  preview.setAttribute('aria-live','polite');
  const actions=element('div','sheet-data-actions');
  const submit=element('button','primary-button',local('创建透视表','Create PivotTable'));
  submit.type='submit';
  submit.disabled=true;
  const reload=button(local('刷新预览','Refresh preview'),()=>void refresh(true));
  actions.append(button(app.tr('close'),()=>app.popups.close(true)),reload,submit);
  form.append(options,preview,status,actions);
  panel.append(element('strong','',title),form);
  let controller:AbortController|undefined;
  let command:Params|undefined;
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
    const base={sourceSheetId,range:source.control.value.trim().toUpperCase()};
    command=undefined;
    submit.disabled=true;
    preview.replaceChildren();
    status.textContent=local('正在预览…','Preparing preview…');
    try {
      if(reset || !previousFields.length) {
        const fields=(await read({view:'pivotSource',...base},job.signal)).fields as PivotField[];
        if(job.signal.aborted) return;
        setChoices(fields);
      }
      const selectors={...base,sheetId:sheet.control.value,destination:destination.control.value.trim().toUpperCase(),
        name:name.control.value.trim(),rowField:Number(rows.control.value),columnField:columns.control.value==='' ? null : Number(columns.control.value),
        valueField:Number(values.control.value),subtotal:aggregate.control.value};
      const plan=await read({view:'pivotPlan',...selectors},job.signal) as unknown as PivotPlan;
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
        command=selectors;
        submit.disabled=false;
      }
    } catch(error) {
      if (!job.signal.aborted) status.textContent=error instanceof Error ? error.message : String(error);
    }
  }
  form.addEventListener('change',event=>{
    if(event.target===sheet.control) destination.control.value=sheet.control.value===sourceSheetId ? fallback : 'A1';
    void refresh(event.target===source.control);
  });
  form.addEventListener('submit',event=>{
    event.preventDefault();
    if(!command || busy || submit.disabled) return;
    const edit=command;
    busy=true;
    submit.disabled=true;
    void apply({kind:'sheet.createPivotTable',...edit}).then(()=>{
      if(!panel.isConnected) return;
      app.popups.close(true);
      locate(String(edit.sheetId),String(edit.destination));
    }).catch(error=>{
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
