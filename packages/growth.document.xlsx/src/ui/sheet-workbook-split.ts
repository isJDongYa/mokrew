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
import { splitEdits } from './sheet-planned-edits.js';
import type { SingleEdit, WorkbookContext, SheetSelection } from './sheet-workbench.js';
import { readOpened, readPreview, readRevision } from './sheet-action-results.js';
import { readPathListing } from '@mokrew/contracts/action-results';
import { finite, list, optional, reader, shape, strings, text } from '@mokrew/contracts/response-checks';
import { createDocumentFile } from '@mokrew/workbench/ui/panel-tools';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';
import { sheetColumn, sheetRange } from '@mokrew/document/sheet-layout';
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { optionalField, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Scope=WorkbookContext['scope'];
type Output={name:string;commands:SingleEdit[]};
type SplitPlan={groups:{name:string;rows:number}[];commands:SingleEdit[];samples?:string[][][];titleRange?:string;outputs?:Output[]};

const readSplitPlan = reader(shape<SplitPlan>({
  groups: list(shape({name:text, rows:finite})), commands: splitEdits,
  samples: optional(list(list(strings))), titleRange: optional(text),
  outputs: optional(list(shape<Output>({name:text, commands:splitEdits}))),
}), 'worksheet split plan');

async function writeFiles(app:Workbench,scope:Scope,path:string,outputs:Output[],progress:(completed:number)=>void) {
  const directory=await app.api('workspace.browse',{workspace:scope.workspace,path}).then(readPathListing);
  const canonical=(name:string)=>name.normalize('NFC').toLowerCase();
  const names=new Set(directory.entries.map(entry=>canonical(entry.name)));
  const jobs=outputs.map(({name,commands})=>{
    const file=name+'.xlsx';
    if(/[\\/:*?"<>|\u0000-\u001f]/u.test(file)||names.has(canonical(file)))
      throw new Error(officeLabel(app,['文件名无效或文件已存在','Invalid or existing file name'])+' · '+file);
    names.add(canonical(file));
    return {path:directory.path+directory.separator+file,commands};
  });
  let completed=0;
  for(const job of jobs){
    const created=await createDocumentFile(app, {path:job.path},scope.workspace);
    const target=await app.api('document.open',{...scope,path:created,editor:true}).then(readOpened);
    const destination={...scope,id:target.id};
    const state=await app.api('document.mode',{...destination,edit:true}).then(readRevision);
    let revision=state.revision;
    for(let start=0;start<job.commands.length;start+=1000){
      const command={kind:'document.batch',commands:job.commands.slice(start,start+1000)};
      const change=await app.api('document.command',{...destination,revision,command}).then(readRevision);
      revision=change.revision;
    }
    await app.api('document.save',destination);
    progress(++completed);
    await app.api('document.discard',destination);
  }
}

export function openSheetWorkbookSplit(app:Workbench,anchor:HTMLElement,selection:SheetSelection,scope:Scope,
  current:()=>Promise<number>,write:(commands:SingleEdit[])=>Promise<void>):void {
  const label=(caption:Caption)=>officeLabel(app,caption);
  const panel=element('div','menu form-popover sheet-workbook-split');
  panel.setAttribute('role','dialog');
  panel.setAttribute('aria-label',label(['分拆工作表','Split worksheet']));
  panel.style.inlineSize='min(560px,94vw)';
  const form=element('form','sheet-local-body');
  const source=input(label(['源范围','Source range']),selection.range);
  const column=element('select');
  const keyLabel=label(['拆分的依据','Split by']);
  column.setAttribute('aria-label',keyLabel);
  const prefix=input(label(['结果工作表名前缀','Result sheet name prefix']));
  const header=input(label(['复制首行标题','Copy the first row as headings']),'','checkbox');
  header.checked=true;
  const includeTitle=input(label(['保留上方合并标题','Keep the merged title above the headings']),'','checkbox');
  includeTitle.checked=true;
  const destination=element('select');
  const destinationLabel=label(['保存到','Save to']);
  destination.setAttribute('aria-label',destinationLabel);
  destination.append(new Option(label(['不同的新工作表','Separate worksheets']),'sheets'),
    new Option(label(['不同的新文件','Separate files']),'files'));
  const path=input(label(['保存文件夹','Destination folder']));
  path.readOnly=true;
  const folder=button(label(['选择目录','Choose folder']),pick);
  const inputs=element('div','sheet-data-options');
  const option=(box:HTMLInputElement)=>{
    const item=element('label','office-flatten-option');
    item.append(box,element('span','',box.placeholder));
    return item;
  };
  inputs.append(field(source.placeholder,source),field(keyLabel,column),option(header),option(includeTitle),
    field(prefix.placeholder,prefix),field(destinationLabel,destination));
  const files=element('div','sheet-local-body');
  files.append(field(path.placeholder,path),folder,element('div','muted',label([
    '独立文件保留结果值、单元格格式、行高和列宽，公式转为结果值。不会覆盖现有文件。',
    'Separate files keep values, cell formatting and dimensions. Formulas become values. Existing files are never overwritten.',
  ])));
  files.hidden=true;
  files.style.display='none';
  const results=element('ul','sheet-workbook-split-results');
  results.setAttribute('aria-label',label(['拟创建的工作表','New worksheet preview']));
  const status=element('output','sheet-find-status');
  status.setAttribute('aria-live','polite');
  const actions=element('div','sheet-data-actions');
  const preview=button(label(['预览分拆','Preview split']),()=>app.act(refresh));
  const close=button(app.tr('close'),()=>app.popups.close(true));
  const apply=button(label(['创建工作表','Create worksheets']),()=>app.act(commit),undefined,'primary-button');
  actions.append(close,preview,apply);
  form.append(inputs,files,status,results,actions);
  panel.append(element('header','sheet-find-title',label(['分拆工作表','Split worksheet'])),form);
  let pending:AbortController|undefined;
  let plan:SplitPlan|undefined;
  let revision=-1;
  let applying=false;
  const stale=()=>new Error(label(['工作簿已更改，请重新预览。','The workbook changed. Preview it again.']));
  const read=async(fields:Fields,signal:AbortSignal)=>{
    const response=await app.api('document.preview',{...scope,sheet:selection.sheet,...fields},signal).then(readPreview);
    if(response.document.revision!==revision)throw stale();
    return response.content;
  };
  function show(){
    const rect=anchor.getBoundingClientRect();
    app.popups.open(new DOMRect(Math.max(8,Math.min(rect.left,innerWidth-570)),rect.bottom,0,0),panel,true,false,'bottom',()=>pending?.abort());
  }
  function pick(){
    let choice='';
    openPathPicker(app, {kind:'directory',title:folder.textContent,...optionalField('workspace', scope.workspace),accept:app.tr('confirm'),
      confirm:async([value])=>{choice=value},cancelled:show,accepted:()=>{path.value=choice;show();sync()}});
  }
  function sync(){
    const exportFiles=destination.value==='files';
    files.hidden=!exportFiles;
    files.style.display=exportFiles?'grid':'none';
    const caption=exportFiles?label(['开始拆分','Split into files']):label(['创建工作表','Create worksheets']);
    apply.textContent=caption;apply.setAttribute('aria-label',caption);
    apply.disabled=applying||!(exportFiles?path.value&&plan?.outputs?.length:plan?.commands.length);
    includeTitle.disabled=!header.checked||applying;
  }
  function clear(){
    pending?.abort();
    pending=undefined;
    plan=undefined;
    results.replaceChildren();
    status.textContent='';
    delete status.dataset.splitGroups;
    sync();
  }
  function report(error:unknown){
    status.textContent=error instanceof Error?error.message:String(error);
  }
  async function prepare(auto=false){
    clear();
    const request=new AbortController();
    const signal=request.signal;
    pending=request;
    const prior=column.value;
    column.replaceChildren();
    preview.disabled=true;
    try{
      revision=await current();
      signal.throwIfAborted();
      if(auto){
        const proposal=await read({view:'selection-region',cell:selection.cell,ranges:[selection.range]},signal);
        if(proposal.expanded)source.value=stringValue(proposal.expanded);
      }
      const bounds=sheetRange(source.value);
      if(!bounds||bounds.sheet)throw new Error(label(['请输入有效的源范围','Enter a valid range.']));
      const width=bounds.end.column-bounds.start.column+1;
      if(width*(bounds.end.row-bounds.start.row+1)>1000)throw new Error(label(['分拆范围最多包含 1000 个单元格。','Select at most 1,000 cells.']));
      const values=new Map<number,string>();
      if(header.checked){
        for(let offset=0;offset<width;offset+=64){
          const data=await read({view:'grid',rowStart:bounds.start.row,rowCount:1,
            columnStart:bounds.start.column+offset,columnCount:Math.min(64,width-offset)},signal);
          for(const cell of records(records(data.rows)[0]?.cells))values.set(Number(cell.column),stringValue(cell.value));
        }
      }
      signal.throwIfAborted();
      for(let i=0;i<width;i++){
        const n=bounds.start.column+i,letter=sheetColumn(n),value=values.get(n);
        column.append(new Option(value?value+' ('+letter+')':letter,String(i+1)));
      }
      if(Number(prior)>0&&Number(prior)<=width)column.value=prior;
    }catch(error){if(!signal.aborted)report(error)}
    finally{if(!signal.aborted)preview.disabled=false}
  }
  async function refresh(){
    if(applying)return;
    if(!column.value)await prepare();
    if(!column.value)return;
    clear();
    const request=new AbortController();
    pending=request;
    const signal=request.signal;
    try{
      if(await current()!==revision){await prepare();report(stale());return}
      const state=await read({view:'sheet-organization'},signal);
      const projected=await read({view:'selection-split',range:source.value,keyColumn:Number(column.value),
        header:header.checked,includeTitle:includeTitle.checked,prefix:prefix.value,files:destination.value==='files',
        nextSheetId:state.nextSheetId,expected:state.expected},signal).then(readSplitPlan);
      if(signal.aborted||!panel.isConnected)return;
      plan=projected;
      const n=projected.groups.length;
      status.textContent=n?n+' '+label(['个分组','groups'])+(projected.titleRange?' · '+projected.titleRange:''):
        label(['所选列需要至少两个不同的分组值。','The selected column needs at least two different group values.']);
      status.dataset.splitGroups=String(n);
      projected.groups.forEach((group,index)=>{
        const row=element('li');
        row.style.display='block';
        row.dataset.splitSheet=group.name;
        row.append(element('strong','',group.name+(projected.outputs?'.xlsx':'')),element('small','',' · '+group.rows+' '+label(['行','rows'])));
        const table=element('table','sheet-range-preview');
        for(const entry of projected.samples?.[index]??[]){
          const line=table.insertRow();
          for(const value of entry)line.insertCell().textContent=value;
        }
        row.append(table);
        results.append(row);
      });
      sync();
    }catch(error){if(!signal.aborted)report(error)}
  }
  async function commit(){
    if(!plan||applying||apply.disabled)return;
    const ready=plan;
    const total=ready.groups.length;
    const controls=[close,preview,apply,source,column,prefix,header,includeTitle,folder,destination];
    applying=true;
    for(const item of controls)item.disabled=true;
    let completed=0;
    const progress=(count:number)=>{
      completed=count;
      status.textContent=label(['已拆分','Split'])+' '+count+'/'+total;
    };
    try{
      if(await current()!==revision)throw stale();
      progress(0);
      if(ready.outputs)await writeFiles(app,scope,path.value,ready.outputs,progress);
      else{await write(ready.commands);progress(total)}
      plan=undefined;
      const message=label(['拆分完毕','Split complete'])+' '+completed+'/'+total;
      if(ready.outputs)status.textContent=message+' · '+path.value;
      else{
        if(panel.isConnected)app.popups.close(true);
        app.alert(message);
      }
    }catch(error){
      status.textContent=completed+'/'+total+' · '+(error instanceof Error?error.message:String(error));
    }finally{
      applying=false;
      for(const item of controls)item.disabled=false;
      sync();
    }
  }
  source.oninput=()=>{clear();column.replaceChildren()};
  source.onchange=header.onchange=()=>void prepare();
  for(const control of [prefix,includeTitle,destination,column])control.oninput=()=>{
    // The header request only depends on the source and header checkbox.
    // Cancelling it here would strand the preview button in its disabled state.
    if(preview.disabled&&!applying){sync();return}
    clear();
  };
  form.onsubmit=event=>{event.preventDefault();app.act(refresh)};
  show();
  const initial=sheetRange(selection.range);
  void prepare(!!initial&&initial.start.column===initial.end.column&&initial.start.row===initial.end.row);
}
