import { gridPickButton } from './sheet-tool-controls.js';
import type { RangePicker } from './sheet-page-setup.js';
import { button, element, field, input } from './dom.js';
import type { Workbench } from './web.js';
import type { SheetWhatIfTool } from './sheet-what-if.js';
import type { SheetAnalysisTool } from './sheet-analysis-tools.js';
import { sheetAddress, sheetColumn } from '@mokrew/document/sheet-layout';

type Fields = Record<string, unknown>;
export type SheetDataTool = 'split' | 'remove' | 'inspect' | 'records' | 'pivot' | 'pivotChart' | 'pivotDetails' | 'pivotFields' | 'compareRanges' | 'appendSheets' | 'pivotDock' | 'pivotDesign' | 'pivotFieldFilter' | 'pivotSlicer' | 'smartFill' | 'splitWorksheet' | 'formulaSteps' | 'formulaGroup' | 'freezeFormula' | 'solver' | 'spelling' | SheetAnalysisTool | SheetWhatIfTool;
type ToolOutput = {
  types?: string[]; outputIndexes?: number[]; rowCount?: number; collisionCount?: number; collisions?: string[]; targetDigest?: string;
  rows?: {ref:string;fields:{cell:string;token:string;type:string;value:unknown}[]}[];
  columns?: number[]; headers?: unknown[]; retained?: number; removed?: number; total?: number;
  groups?: {value?:unknown;values?:unknown[];cells?:string[];rows?:number[];count?:number;kind?:string}[];
};

export function openSheetDataTool(app: Workbench, anchor: HTMLElement, mode: Exclude<SheetDataTool,'records' | 'pivot' | 'pivotChart' | 'pivotDetails' | 'pivotFields' | 'compareRanges' | 'appendSheets' | 'pivotDock' | 'pivotDesign' | 'pivotFieldFilter' | 'pivotSlicer' | 'smartFill' | 'splitWorksheet' | 'formulaSteps' | 'formulaGroup' | 'freezeFormula' | 'solver' | 'spelling' | SheetAnalysisTool | SheetWhatIfTool>, sheetId: string, range: string,
  read: (query: Fields, signal: AbortSignal) => Promise<Fields>, apply: (command: Fields) => Promise<void>,
  locate: (cell:string) => void, pick:RangePicker): void {
  const local = (zh:string,en:string) => app.language.startsWith('zh') ? zh : en;
  const label = mode==='split' ? local('分列','Text to columns') : mode==='remove'
    ? local('删除重复项','Remove duplicates') : local('检查重复值','Inspect duplicate values');
  const view = mode==='split' ? 'textToColumns' : mode==='remove' ? 'duplicateRows' : 'duplicateCells';
  const panel = element('div','menu form-popover sheet-data-tool');
  panel.setAttribute('role','dialog');
  panel.setAttribute('aria-label',label);
  const form=element('form');
  const top=element('div','sheet-data-options');
  const body=element('div','sheet-data-preview');
  body.setAttribute('aria-live','polite');
  const status=element('div','sheet-data-status muted');
  status.setAttribute('role','status');
  const source=input(local('源范围','Source range'),range);
  const destination=input(local('目标首格','Destination start'),range.split(':')[0]);
  const option = (label:string, values:readonly (readonly [string,string])[], initial:string) => {
    const menu = element('select');
    menu.setAttribute('aria-label',label);
    menu.append(...values.map(([val,text])=>new Option(text,val)));
    menu.value=initial;
    return menu;
  };
  function check(caption:string, initial:boolean) {
    const box=element('input');
    box.type='checkbox';
    box.checked=initial;
    const item=element('label','sheet-data-check');
    item.append(box,element('span','',caption));
    return {box,item};
  }
  const delimiter=option(local('分隔符','Delimiter'),[
    ['comma',local('逗号','Comma')],['semicolon',local('分号','Semicolon')],['tab',local('制表符','Tab')],
    ['space',local('空格','Space')],['other',local('自定义','Custom')],
  ],'comma');
  const otherDelimiter=input(local('自定义分隔符','Custom delimiter'),'');
  const otherField=field(local('自定义分隔符','Custom delimiter'),otherDelimiter);
  otherField.hidden=true;
  const qualifier=option(local('文本限定符','Text qualifier'),[
    ['"',local('双引号','Double quote')],["'",local('单引号','Single quote')],['none',local('无','None')],
  ],'"');
  const collapse=check(local('合并连续分隔符','Treat consecutive delimiters as one'),false);
  const overwrite=check(local('覆盖目标中的已有值','Overwrite existing destination values'),false);
  overwrite.item.hidden=true;
  const head=check(local('数据包含表头','Data has headers'),true);
  const letterCase=check(local('区分大小写','Match case'),false);
  const blanks=check(local('包含空值','Include blanks'),true);
  const keyColumns=element('fieldset','sheet-data-keys');
  const keyLabel=element('legend','',local('参与判重的列','Columns used for duplicate keys'));
  keyColumns.append(keyLabel);
  let selectedKeys:number[]|undefined;
  let chosenTypes:string[]=[];
  let splitResult:ToolOutput|undefined;
  let request:AbortController|undefined;
  let currentQuery:Fields|undefined;
  let applying=false;
  const types = [
    ['text',local('文本','Text')],['auto',local('自动识别','Automatic')],['number',local('数字','Number')],
    ['date',local('日期','Date (Y-M-D)')],['logical',local('逻辑值','Logical')],['skip',local('跳过','Skip')],
  ] as const;
  top.append(field(local('源范围','Source range'),source));
  const method=option(local('分列方式','Mode'),[['delimiter',local('分隔符号','Delimited')],['fixed',local('固定宽度','Fixed width')]],'delimiter');
  const cuts=input(local('断点位置','Column breaks'),'');
  const marks=element('div','sheet-column-breaks');
  const byDelimiter=element('div','sheet-data-options');
  byDelimiter.append(field(local('分隔符','Delimiter'),delimiter),otherField,field(local('文本限定符','Text qualifier'),qualifier),collapse.item);
  const byWidth=element('div','sheet-column-cuts');
  byWidth.append(field(local('断点位置（字符数，用逗号分隔）','Break after characters (comma separated)'),cuts),marks);
  const destinationField=field(local('目标首格','Destination start'),destination);
  if (mode==='split') top.append(field(local('分列方式','Mode'),method),byDelimiter,byWidth,destinationField,overwrite.item);
  else top.append(...(mode==='remove' ? [head.item,letterCase.item,keyColumns] : [letterCase.item,blanks.item]));
  const actions=element('div','sheet-data-actions');
  const submit=element('button','primary-button',mode==='split' ? local('应用分列','Apply split') : local('删除重复项','Remove duplicates'));
  submit.type='submit';
  submit.disabled=true;
  const preview=button(local('刷新预览','Refresh preview'),()=>void refresh());
  const close=button(app.tr('close'),()=>app.popups.close(true));
  actions.append(close,preview);
  let step=1;
  const go=(v:number)=>{step=v;advance();void refresh()};
  const next=button(local('下一步','Next'),()=>go(step+1));
  const back=button(local('上一步','Back'),()=>go(step-1));
  const chooseTarget=mode==='split'?gridPickButton(app,panel,destination,pick,true):undefined;
  const stage=element('span','muted');
  if(chooseTarget)actions.append(stage,back,next,chooseTarget);
  const offsets=()=>cuts.value.trim().split(/[,，\s]+/u).filter(Boolean).map(Number);
  function advance(){
    if(!chooseTarget)return;
    panel.dataset.splitStep=String(step);
    stage.textContent=step+' / 3';
    byWidth.hidden=step!==2||method.value!=='fixed';
    byDelimiter.hidden=step!==2||method.value==='fixed';
    back.hidden=step===1;
    submit.hidden=chooseTarget.hidden=destinationField.hidden=step!==3;
    next.hidden=step===3;
    overwrite.item.hidden=step!==3||!splitResult?.collisionCount;
  }
  const showRuler=(values:string[])=>{
    const raw=values.join('');
    if(!raw)return;
    const breaks=offsets();
    marks.replaceChildren(...Array.from(raw).slice(0,256).map((glyph,index)=>{
      const at=index+1;
      const toggle=button(String(at),()=>{
        cuts.value=(breaks.includes(at)?breaks.filter(n=>n!==at):[...breaks,at].sort((a,b)=>a-b)).join(',');
        void refresh();
      });
      toggle.textContent=glyph;
      toggle.title=String(at);
      toggle.setAttribute('aria-pressed',String(breaks.includes(at)));
      return toggle;
    }));
  };
  advance();
  if (mode!=='inspect') actions.append(submit);
  form.append(top,body,status,actions);
  panel.append(element('strong','',label),form);
  const display = (value:unknown) => value===null || value===undefined || value==='' ? local('空值','Blank')
    : String(value);
  function query():Fields {
    const base={view,sheetId,range:source.value.trim().toUpperCase()};
    if (mode==='split') {
      const delimiters:Record<string,string>={comma:',',semicolon:';',tab:'\t',space:' '};
      return {...base,...(method.value==='fixed'?{breaks:step===1?[]:offsets()}:{}),destination:destination.value.trim().toUpperCase(),delimiter:delimiters[delimiter.value] ?? otherDelimiter.value,
        qualifier:qualifier.value,collapse:collapse.box.checked,columns:chosenTypes};
    }
    return {...base,caseSensitive:letterCase.box.checked,
      ...(mode==='remove' ? {hasHeader:head.box.checked,columns:selectedKeys} : {includeBlank:blanks.box.checked})};
  }
  function render(result: ToolOutput) {
    body.replaceChildren();
    if (mode==='split') {
      const table=element('table','');
      const typesRow=element('tr');
      typesRow.append(element('th','',local('源格','Source')));
      for (const [i,type] of (result.types??[]).entries()) {
        const selector=option(local('目标列','Destination field')+' '+(i+1),types,type);
        selector.disabled=step!==3;
        selector.dataset.dataSplitType=String(i);
        selector.addEventListener('change',() => {
          chosenTypes=Array.from(body.querySelectorAll<HTMLSelectElement>('[data-data-split-type]'),item=>item.value);
          void refresh();
        });
        const head=element('th');
        head.append(selector);
        typesRow.append(head);
      }
      table.append(typesRow);
      for (const row of result.rows??[]) {
        const record=element('tr');
        record.append(element('th','',row.ref));
        const byColumn=new Map((result.outputIndexes??[]).map((index,slot)=>[index,row.fields[slot]] as const));
        for (const [column] of (result.types??[]).entries()) {
          const value=byColumn.get(column);
          const cell=element('td','',value ? value.type==='date' ? String(value.value).slice(0,10) : display(value.value) : '—');
          if (value) { cell.dataset.dataSplitCell=value.cell; cell.dataset.dataSplitKind=value.type }
          record.append(cell);
        }
        table.append(record);
      }
      body.append(table);
      const count=result.collisionCount??0;
      if(method.value==='fixed')showRuler(result.rows?.[0]?.fields.map(c=>c.token)??[]);
      overwrite.item.hidden=step!==3||!count;
      status.textContent=count ? local('已有值会被覆盖 ','Existing values would be overwritten ') + (result.collisions??[]).join(', ')
        : local('待分列行数 ','Rows to split ') + result.rowCount;
      splitResult=result;
      submit.disabled=Boolean(count&&!overwrite.box.checked);
      return;
    }
    if (mode==='remove') {
      keyColumns.replaceChildren(keyLabel);
      const start=sheetAddress(source.value.trim().split(':')[0]??'')?.column??1;
      for (const [i,value] of (result.headers??[]).entries()) {
        const letter=sheetColumn(start+i);
        const title=letter + (head.box.checked && value!==null ? ' · '+display(value) : '');
        const control=check(title,(result.columns??[]).includes(i+1));
        control.box.dataset.dataKeyColumn=String(i+1);
        control.box.addEventListener('change',()=> {
          selectedKeys=Array.from(keyColumns.querySelectorAll<HTMLInputElement>('input:checked'),box=>Number(box.dataset.dataKeyColumn));
          if (selectedKeys.length) void refresh();
          else {
            // An older response must not restore a now deselected key.
            request?.abort();
            currentQuery=undefined;
            submit.disabled=true;
            body.replaceChildren();
            status.textContent=local('请选择至少一列。','Select at least one column.');
          }
        });
        keyColumns.append(control.item);
      }
      submit.disabled=!result.removed;
      status.textContent=local('保留 ','Retained ') + result.retained + ' · ' + local('删除 ','Removed ') + result.removed;
    } else status.textContent=local('重复值组数 ','Duplicate groups ') + result.total;
    for (const group of result.groups??[]) {
      const line=element('div','sheet-data-duplicate');
      const name=element('strong','',group.values ? group.values.map(display).join(' · ') : display(group.value));
      line.append(name);
      if (group.rows) line.append(element('span','',group.rows.join(', ')));
      for (const cell of group.cells??[]) line.append(button(cell,()=>{app.popups.close();locate(cell)}));
      body.append(line);
    }
  }
  let inferHeader=mode==='remove';
  async function refresh() {
    if (applying) return;
    request?.abort();
    if(mode==='split'){
      overwrite.box.checked=false;
      overwrite.item.hidden=true;
      splitResult=undefined;
    }
    const controller=new AbortController();
    request=controller;
    currentQuery=undefined;
    submit.disabled=true;
    const fields=query();
    try {
      const result=await read(fields,controller.signal) as ToolOutput;
      if (controller.signal.aborted) return;
      if(inferHeader){
        inferHeader=false;
        if(result.headers?.some(v=>typeof v==='number'||typeof v==='boolean'||typeof v==='string'&&/^[-+]?\d+(?:\.\d+)?$/u.test(v))){
          head.box.checked=false;
          return void refresh();
        }
      }
      render(result);
      currentQuery=mode==='split'?{...fields,targetDigest:result.targetDigest}:fields;
    } catch(error) {
      if (controller.signal.aborted) return;
      status.textContent=error instanceof Error ? error.message : String(error);
    }
  }
  for (const item of [method,cuts,source,destination,delimiter,otherDelimiter,qualifier,collapse.box,head.box,letterCase.box,blanks.box]) {
    if(mode==='split'&&item instanceof HTMLInputElement&&item.type!=='checkbox')item.addEventListener('input',()=>{
      request?.abort();
      currentQuery=undefined;
      overwrite.box.checked=false;
      overwrite.item.hidden=submit.disabled=true;
    });
    item.addEventListener('change',()=>{
      if(item===source) selectedKeys=undefined;
      if(item===method||item===cuts||item===source||item===delimiter||item===qualifier||item===collapse.box||item===otherDelimiter){chosenTypes=[];advance()}
      if(item===destination||item===source)overwrite.box.checked=false;
      if(item===delimiter) otherField.hidden=delimiter.value!=='other';
      void refresh();
    });
  }
  overwrite.box.addEventListener('change',()=> {submit.disabled=!currentQuery || Boolean(splitResult?.collisionCount&&!overwrite.box.checked)});
  form.addEventListener('submit',event=>{
    event.preventDefault();
    if(mode==='split'&&step<3){go(step+1);return}
    if (submit.disabled || !currentQuery || applying) return;
    const {view:_view,...fields}=currentQuery;
    applying=true;
    submit.disabled=true;
    void apply({kind:mode==='split'?'sheet.textToColumns':'sheet.removeDuplicates',...fields,
      ...(mode==='split'?{allowOverwrite:overwrite.box.checked}:{})}).then(()=> {
      if(panel.isConnected) app.popups.close(true);
    }).catch(error=>{
      applying=false;
      submit.disabled=!currentQuery;
      status.textContent=error instanceof Error ? error.message : String(error);
    });
  });
  const position=anchor.getBoundingClientRect();
  app.popups.open(new DOMRect(Math.max(8,Math.min(position.left,innerWidth-680)),position.bottom,0,0),
    panel,true,false,'bottom',()=>request?.abort());
  void refresh();
}
