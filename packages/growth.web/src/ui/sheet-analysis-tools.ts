import { button, element, field, input } from './dom.js';
import type { Workbench } from './web.js';
import { sheetAddress, sheetColumn } from '@mokrew/document/sheet-layout';

type Fields=Record<string,unknown>;
export type SheetAnalysisTool='subtotal'|'consolidate'|'cleanup';
type Source={id:string;name:string};
type Row={kind:string;fields:{cell:string;value:unknown;formula?:string}[]};
type Result={
  rows?:Row[]; schema?:unknown[]; rowCount?:number; groups?:number; sources?:number; destination?:string;
  blockers?:string[]; collisions?:string[]; collisionCount?:number; totalChanges?:number;
  changes?:{cell:string;before:string;after:unknown;type:string}[];
};

export function openSheetAnalysisTool(app:Workbench, anchor:HTMLElement, mode:SheetAnalysisTool, sheetId:string, range:string,
  sheets: Source[], read:(query:Fields,signal:AbortSignal)=>Promise<Fields>,apply:(edit:Fields)=>Promise<void>,locate:(cell:string)=>void):void {
  const local=(zh:string,en:string)=>app.language.startsWith('zh') ? zh : en;
  const label=mode==='subtotal' ? local('分类汇总','Subtotals') : mode==='consolidate' ? local('合并计算','Consolidate')
    : local('清理预览','Cleanup preview');
  const view=mode==='subtotal' ? 'categorizedSubtotal' : mode==='consolidate' ? 'consolidateRanges' : 'cleanupPreview';
  const panel=element('div','menu form-popover sheet-data-tool sheet-analysis-tool');
  panel.setAttribute('role','dialog');
  panel.setAttribute('aria-label',label);
  const form=element('form');
  const options=element('div','sheet-data-options');
  const output=element('div','sheet-data-preview');
  output.setAttribute('aria-live','polite');
  const status=element('div','sheet-data-status muted');
  status.setAttribute('role','status');
  const actions=element('div','sheet-data-actions');
  const withHeader=check(local('跳过表头','Skip header'),true);
  const top=check(local('使用首行标签','Use top-row labels'),false);
  const left=check(local('使用首列标签','Use left-column labels'),false);
  const excludeHidden=check(local('忽略手动隐藏的行','Exclude manually hidden rows'),false);
  const overwrite=check(local('覆盖已有目标单元格','Overwrite occupied output cells'),false);
  overwrite.item.hidden=true;
  const source=textField(local('源范围','Source range'),range);
  const first=range.split(':')[0] ?? 'A1';
  const start=sheetAddress(first);
  const end=sheetAddress(range.split(':').at(-1) || range);
  const fallback=mode==='subtotal' ? sheetColumn(start?.column ?? 1)+(Math.max(start?.row ?? 1,end?.row ?? 1)+2) : first;
  const destination=textField(local('目标首格','Destination start'),fallback);
  const operation=dropdown(local('汇总方式','Function'),[
    ['SUM',local('求和','Sum')], ['AVERAGE',local('平均值','Average')], ['COUNT',local('数值计数','Count numbers')],
    ['COUNTA',local('非空计数','Count nonblank')], ['MAX',local('最大值','Maximum')], ['MIN',local('最小值','Minimum')],
    ['PRODUCT',local('乘积','Product')],['STDEV',local('样本标准差','Sample standard deviation')],
    ['STDEVP',local('总体标准差','Population standard deviation')], ['VAR',local('样本方差','Sample variance')],
    ['VARP',local('总体方差','Population variance')],
  ]);
  const grouping=dropdown(local('分类字段','Group field'),[['1',local('第 1 列','Column 1')]]);
  const keys=element('fieldset','sheet-data-keys sheet-analysis-keys');
  const ruleChoices=[
    ['trim',local('去除首尾空白','Trim leading and trailing whitespace'),true],
    ['collapse-space',local('合并连续空格','Collapse repeated spaces'),true],
    ['remove-controls',local('删除控制字符','Remove control characters'),false],
    ['upper',local('转为大写','Uppercase'),false],['lower',local('转为小写','Lowercase'),false],
    ['replace',local('替换文本','Replace literal text'),false],
    ['convert-number',local('将数字文本转为数值','Convert numeric text'),false],
  ] as const;
  const rules=ruleChoices.map(([kind,name,initial])=>({kind,name,...check(name,initial)}));
  const find=textField(local('查找文本','Find text'),'');
  const replacement=textField(local('替换为','Replace with'),'');
  const selectedColumns=textField(local('指定列序号（可选）','Column numbers (optional)'),'');
  const refs=element('div','sheet-analysis-sources');
  const entries:{sheet:HTMLSelectElement; range:HTMLInputElement; row:HTMLElement}[]=[];
  let schema:unknown[]=[];
  let groups=new Set([2]);
  let applying=false;
  let pending:AbortController|undefined;
  let current:Result|undefined;
  let command:Fields|undefined;
  const submit=element('button','primary-button',local('写入工作表','Write to worksheet'));
  submit.type='submit';
  submit.disabled=true;
  const refreshButton=button(local('刷新预览','Refresh preview'),()=>void refresh());

  if (mode==='consolidate') {
    options.append(field(destination.label,destination.control),field(operation.label,operation.control),top.item,left.item);
    const header=element('div','sheet-data-actions');
    header.append(button(local('添加来源','Add source'),()=>{addSource('', ''); void refresh();}));
    refs.append(header);
    addSource(sheetId,'');
    addSource(sheets.find(sheet=>sheet.id!==sheetId)?.id ?? sheetId,'');
  } else {
    options.append(field(source.label,source.control));
    if (mode==='subtotal') options.append(field(destination.label,destination.control),field(grouping.label,grouping.control),
      field(operation.label,operation.control),keys,excludeHidden.item);
    else {
      const ruleList=element('fieldset','sheet-data-keys');
      ruleList.append(element('legend','',local('按顺序预览规则','Rules in preview order')),...rules.map(rule=>rule.item));
      options.append(field(selectedColumns.label,selectedColumns.control),withHeader.item,ruleList,field(find.label,find.control),field(replacement.label,replacement.control));
    }
  }
  actions.append(button(app.tr('close'),()=>app.popups.close(true)),refreshButton);
  if (mode!=='cleanup') actions.append(submit);
  form.append(options);
  if(mode==='consolidate') form.append(refs);
  form.append(output,status,overwrite.item,actions);
  panel.append(element('strong','',label),form);

  function textField(label:string,value:string) {
    const control=input(label,value);
    control.setAttribute('aria-label',label);
    return {label,control};
  }
  function dropdown(label:string,entries:readonly(readonly[string,string])[]) {
    const control=element('select');
    control.setAttribute('aria-label',label);
    control.append(...entries.map(([value,text])=>new Option(text,value)));
    return {label,control};
  }
  function check(label:string,checked:boolean) {
    const control=element('input');
    control.type='checkbox';
    control.checked=checked;
    control.setAttribute('aria-label',label);
    const item=element('label','sheet-data-check');
    item.append(control,element('span','',label));
    return {control,item};
  }
  function reindexSources() {
    entries.forEach(({sheet,range,row},index)=>{
      sheet.setAttribute('aria-label',local('来源工作表 ','Source sheet ')+(index+1));
      range.setAttribute('aria-label',local('来源范围 ','Source range ')+(index+1));
      const remove=row.querySelector('button');
      if (remove) remove.disabled=entries.length<=2;
    });
  }
  function addSource(id:string,value:string) {
    const row=element('div','sheet-analysis-source');
    const sheet=dropdown(local('工作表','Sheet'),sheets.map(({id,name})=>[id,name])).control;
    sheet.value=id || sheets[0]?.id || '';
    const range=input(local('范围，如 B4:D20','Range, e.g. B4:D20'),value);
    const remove=button(local('移除','Remove'),()=>{
      entries.splice(entries.findIndex(entry=>entry.row===row),1);
      row.remove(); reindexSources(); void refresh();
    });
    entries.push({sheet,range,row});
    row.append(sheet,range,remove);
    refs.append(row);
    reindexSources();
  }
  function selectableFields(headers:unknown[]) {
    if (JSON.stringify(headers)===JSON.stringify(schema)) return;
    schema=headers;
    const prior=Number(grouping.control.value);
    grouping.control.replaceChildren(...headers.map((header,index)=>new Option(
      header===null || header==='' ? local('第 ','Column ')+(index+1) : String(header),String(index+1))));
    grouping.control.value=String(Math.min(prior || 1,headers.length));
    rebuildKeys();
  }
  function rebuildKeys() {
    const group=Number(grouping.control.value);
    groups=new Set([...groups].filter(column=>column<=schema.length && column!==group));
    if(!groups.size) {
      const first=schema.findIndex((_,index)=>index+1!==group)+1;
      if(first) groups.add(first);
    }
    keys.replaceChildren(element('legend','',local('需要汇总的字段','Columns to summarize')));
    schema.forEach((label,index)=>{
      const column=index+1;
      if(column===group) return;
      const selected=check(String(label || local('第 ','Column ')+column),groups.has(column));
      selected.control.dataset.analysisColumn=String(column);
      selected.control.addEventListener('change',()=>{
        if(selected.control.checked) groups.add(column); else groups.delete(column);
      });
      keys.append(selected.item);
    });
  }

  const query=():Fields=>{
    const sourceRange=source.control.value.trim().toUpperCase();
    const base={sheetId,view};
    if (mode==='cleanup') {
      const columns=selectedColumns.control.value.split(/[\s,，]+/u).filter(Boolean).map(Number);
      return {...base,range:sourceRange,hasHeader:withHeader.control.checked,...(columns.length ? {columns} : {}),
        rules:rules.filter(rule=>rule.control.checked).map(({kind})=>kind==='replace'
          ? {kind,find:find.control.value,replace:replacement.control.value} : {kind})};
    }
    const target={...base,destination:destination.control.value.trim().toUpperCase(),operation:operation.control.value};
    if (mode==='subtotal') return {...target,range:sourceRange,groupColumn:Number(grouping.control.value),
      ...(schema.length ? {columns:[...groups]} : {}),...(excludeHidden.control.checked ? {excludeHidden:true} : {})};
    return {...target,useTopRow:top.control.checked,useLeftColumn:left.control.checked,
      sources:entries.map(entry=>({sheetId:entry.sheet.value,range:entry.range.value.trim().toUpperCase()}))};
  };
  function render(result:Result) {
    if (result.schema && mode==='subtotal') selectableFields(result.schema);
    const table=element('table');
    const body=element('tbody');
    table.append(body);
    if (result.changes) {
      const head=element('tr');
      head.append(...[local('单元格','Cell'),local('清理前','Before'),local('清理后','After')].map(name=>element('th','',name)));
      body.append(head);
      for (const change of result.changes) {
        const row=element('tr');
        row.dataset.cleanupCell=change.cell;
        const link=button(change.cell,()=> {app.popups.close(true);locate(change.cell);});
        const cell=element('td'); cell.append(link);
        row.append(cell,element('td','',change.before),element('td','',String(change.after)));
        body.append(row);
      }
      status.textContent=local(`需清理 ${result.totalChanges} 个单元格`,`${result.totalChanges} cells would change`);
      output.replaceChildren(table);
      return;
    }
    for (const row of result.rows ?? []) {
      const tr=element('tr');
      tr.dataset.analysisKind=row.kind;
      for (const {cell,value,formula} of row.fields) {
        const td=element(row.kind==='header'?'th':'td','',value===null || value===undefined ? '' : String(value));
        td.dataset.analysisCell=cell;
        if(formula) td.title='='+formula;
        tr.append(td);
      }
      body.append(tr);
    }
    output.replaceChildren(table);
    const details=[result.destination,local(`${result.rowCount} 行`,`${result.rowCount} rows`),
      ...result.blockers ?? [], ...result.collisions?.length ? [local('已有内容 ','Occupied ')+result.collisions.join(', ')] : []];
    status.textContent=details.filter(Boolean).join(' · ');
    overwrite.item.hidden=!result.collisionCount;
    submit.disabled=Boolean(result.blockers?.length || result.collisionCount && !overwrite.control.checked);
  }
  async function refresh() {
    if (applying) return;
    pending?.abort();
    const request=new AbortController();
    pending=request;
    command=undefined;
    current=undefined;
    overwrite.control.checked=false;
    overwrite.item.hidden=true;
    submit.disabled=true;
    const fields=query();
    output.replaceChildren();
    status.textContent=local('正在预览…','Preparing preview…');
    try {
      const result=await read(fields,request.signal) as unknown as Result;
      if (request.signal.aborted) return;
      current=result;
      command=fields;
      render(result);
    } catch (error) {
      if(!request.signal.aborted) status.textContent=error instanceof Error ? error.message : String(error);
    }
  }
  // Do not submit stale output coordinates when Enter precedes change.
  form.addEventListener('input',event=>{
    if (!(event.target instanceof HTMLInputElement) || event.target.type==='checkbox') return;
    pending?.abort();
    command=undefined;
    current=undefined;
    overwrite.control.checked=false;
    submit.disabled=true;
  });
  form.addEventListener('change',event=>{
    if(event.target===overwrite.control) {
      submit.disabled=!current || Boolean(current.blockers?.length || current.collisionCount && !overwrite.control.checked);
      return;
    }
    if (event.target===source.control) {
      schema=[];
      grouping.control.replaceChildren(new Option(local('第 1 列','Column 1'),'1'));
      groups=new Set([2]);
    }
    if (event.target===grouping.control) rebuildKeys();
    if (event.target===rules.find(rule=>rule.kind==='upper')?.control && rules.find(rule=>rule.kind==='upper')?.control.checked) {
      const lower=rules.find(rule=>rule.kind==='lower');
      if(lower) lower.control.checked=false;
    }
    if (event.target===rules.find(rule=>rule.kind==='lower')?.control && rules.find(rule=>rule.kind==='lower')?.control.checked) {
      const upper=rules.find(rule=>rule.kind==='upper');
      if(upper) upper.control.checked=false;
    }
    void refresh();
  });
  form.addEventListener('submit',event=>{
    event.preventDefault();
    if (!command || !current || submit.disabled || mode==='cleanup') return;
    const {view:_view,...edit}=command;
    applying=true;
    submit.disabled=true;
    void apply({kind:mode==='subtotal'?'sheet.categorizedSubtotal':'sheet.consolidateRanges',...edit,
      allowOverwrite:overwrite.control.checked}).then(()=>{
      if(!panel.isConnected) return;
      app.popups.close(true);
      locate(String(edit.destination));
    }).catch(error=>{
      applying=false;
      submit.disabled=false;
      if(panel.isConnected) status.textContent=error instanceof Error ? error.message : String(error);
    });
  });
  const rect=anchor.getBoundingClientRect();
  app.popups.open(new DOMRect(Math.max(8,Math.min(rect.left,innerWidth-680)),rect.bottom,0,0),
    panel,true,false,'bottom',()=>pending?.abort());
  void refresh();
}
