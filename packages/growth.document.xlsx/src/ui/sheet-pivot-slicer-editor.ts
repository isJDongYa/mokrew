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
import type { SingleEdit, SpreadsheetEdit, SheetTools, SheetSelection } from './sheet-workbench.js';
import { itemAt, isList, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { recordsOf, textFields } from './sheet-inputs.js';
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';

import type { Workbench } from '@mokrew/growth.web/ui/web';
import { sheetAddress,sheetColumn,sheetLimits } from '@mokrew/document/sheet-layout';

type Available={pivotId:string;name:string;fields:{index:number;name:string}[];error?:string};
function slicerFields(value: Fields): value is Available {
  return textFields(value,'pivotId','name') && recordsOf(value.fields,
    field => typeof field.index === 'number' && typeof field.name === 'string');
}

type Option={name:string;detail?:string;checked?:boolean;locked?:boolean};

function slicerDialog(app:Workbench,anchor:HTMLElement,css:string,title:string,
  commit:(selection:number[])=>Promise<void>,preview?:(selection:number[])=>{message:string;disabled:boolean}) {
  const label=(caption:Caption)=>officeLabel(app,caption);
  const panel=element('section','menu sheet-slicer-dialog '+css);
  panel.setAttribute('role','dialog');
  panel.setAttribute('aria-label',title);
  const list=element('div','sheet-slicer-fields');
  const status=element('div','sheet-slicer-note');
  status.setAttribute('role','status');
  const error=element('div','sheet-slicer-error');
  error.setAttribute('role','alert');
  const actions=element('div','sheet-slicer-actions');
  const cancel=button(label(['取消','Cancel']),()=>app.popups.close(true));
  const submit=button(label(['确定','OK']),()=>void save(),undefined,'primary-button');
  const controller=new AbortController();
  const checks:HTMLInputElement[]=[];
  const selected=()=>checks.flatMap((c,i)=>c.checked?[i]:[]);
  function update(){
    const indexes=selected();
    const state=preview?.(indexes);
    if(state)status.textContent=state.message;
    submit.disabled=cancel.disabled||(state?.disabled??!indexes.length);
    error.textContent='';
  }
  function populate(rows:Option[]){
    if(controller.signal.aborted)return;
    for(const row of rows){
      const caption=element('label');
      const check=input(row.name,'','checkbox');
      check.checked=!!row.checked;
      check.disabled=!!row.locked;
      check.setAttribute('aria-label',row.name);
      const name=element('span','',row.name);
      name.title=row.name;
      caption.append(check,name);
      if(row.detail!==undefined){
        const sub=element('span','',row.detail);
        sub.title=row.detail;
        caption.append(sub);
      }
      list.append(caption);
      checks.push(check);
    }
    update();
  }
  async function save(){
    if(submit.disabled||controller.signal.aborted)return;
    submit.disabled=cancel.disabled=true;
    try{
      await commit(selected());
      if(!controller.signal.aborted)app.popups.close(true);
    }catch(reason){
      cancel.disabled=false;
      update();
      error.textContent=reason instanceof Error?reason.message:String(reason);
    }
  }
  submit.disabled=true;
  actions.append(cancel,submit);
  panel.append(element('strong','sheet-slicer-title',title),list,status,error,actions);
  list.onchange=update;
  panel.onkeydown=event=>{
    if(event.key==='Enter'&&!event.isComposing&&!(event.target instanceof HTMLButtonElement)
        &&!(event.target instanceof HTMLElement&&event.target.tagName==='SUMMARY')){
      event.preventDefault();
      submit.click();
    }
  };
  app.popups.open(anchor.getBoundingClientRect(),panel,true,false,'bottom',()=>controller.abort());
  return {panel,list,populate,status,error,signal:controller.signal};
}

function at(cell:string,index:number) {
  const start=sheetAddress(cell);
  if(!start)throw new Error('请输入有效的锚定单元格。');
  const column=start.column+4*(index%3),row=start.row+14*Math.floor(index/3);
  if(column>sheetLimits.columns||row>sheetLimits.rows)throw new Error('切片器超出工作表边界，请更换起始单元格。');
  return sheetColumn(column)+row;
}
function transaction(commands:SingleEdit[]):SpreadsheetEdit{
  return commands.length===1?itemAt(commands, 0):{kind:'document.batch',commands};
}
export function openPivotSlicerInsertion(app:Workbench,anchor:HTMLElement,selection:SheetSelection,
    query:(fields:Fields,signal:AbortSignal)=>Promise<Fields>,apply:(command:SpreadsheetEdit)=>Promise<void>) {
  const label=(caption:Caption)=>officeLabel(app,caption);
  let pivot:Available|undefined;
  const position=input(label(['锚定单元格','Anchor cell']),
    sheetColumn(Math.min(sheetLimits.columns,selection.column+3))+selection.row);
  const caption=input(label(['切片器标题','Slicer caption']));
  position.setAttribute('aria-label',position.placeholder);
  caption.setAttribute('aria-label',caption.placeholder);
  const picker=slicerDialog(app,anchor,'sheet-pivot-slicer-editor',label(['插入切片器','Insert slicer']),async indexes=>{
    const current=pivot;
    if(!current)return;
    await apply(transaction(indexes.map((index,i)=>({kind:'sheet.insertPivotSlicer',sheetId:selection.sheet,
      pivotId:current.pivotId,field:itemAt(current.fields, index).index,cell:at(position.value.trim(),i),
      caption:indexes.length===1?caption.value.trim():''}))));
  });
  const details=element('details','sheet-slicer-position');
  details.append(element('summary','',label(['位置和标题','Position and caption'])),field(position.placeholder,position),field(caption.placeholder,caption));
  picker.list.after(details);
  picker.list.addEventListener('change',()=>{caption.disabled=picker.list.querySelectorAll('input:checked').length>1});
  picker.status.textContent=label(['正在读取透视表字段…','Reading pivot fields…']);
  void query({view:'pivotSlicerOptions',sheetId:selection.sheet,cell:selection.cell},picker.signal).then(result=>{
    if(picker.signal.aborted)return;
    if(typeof result.error === 'string'){picker.status.textContent=result.error;return}
    if (!slicerFields(result)) throw new Error('Invalid PivotTable slicer');
    pivot=result;
    picker.status.textContent=pivot.fields.length?pivot.name:label(['缓存中没有可用的切片器字段','The cache has no available slicer fields']);
    if(pivot.fields.length)picker.status.classList.add('sheet-slicer-context');
    picker.populate(pivot.fields);
  }).catch((reason: unknown)=>{
    if(!picker.signal.aborted)picker.status.textContent=reason instanceof Error?reason.message:String(reason);
  });
}

export function openTableSlicerInsertion(tools:SheetTools,anchor:HTMLElement,sheetId:string,table:Fields,cell:string){
  const fields=records(table.columns).map(col=>({name:stringValue(col.name)}));
  const picker=slicerDialog(tools.app,anchor,'sheet-table-slicers',tools.label(['插入切片器','Insert slicer']),async indexes=>{
    const target={sheetId,tableId:stringValue(table.id)};
    const commands:SingleEdit[]=indexes.map((field,i)=>({kind:'sheet.insertTableSlicer',...target,field,cell:at(cell,i)}));
    if(!table.filter)commands.unshift({kind:'sheet.updateTable',...target,autoFilter:true});
    await tools.dispatch(transaction(commands));
  });
  picker.populate(fields);
}

export function openReportConnections(tools:SheetTools,anchor:HTMLElement,source:Fields,sheets:Fields[]){
  const name=stringValue(source.caption)||stringValue(source.field);
  const reports=sheets.flatMap(sheet=>records(sheet.pivotReports).flatMap(table=>{
    const item=records(table.connections).find(c=>c.cachePart===source.cachePart);
    if(!item)return [];
    return [{name:stringValue(table.name),detail:stringValue(sheet.name),checked:isList(item.refs)&&item.refs.includes(table.name),
      sheetId:sheet.id,pivotId:table.id,locked:object(sheet.protection).sheet===true}];
  }));
  const picker=slicerDialog(tools.app,anchor,'slicer-reports',tools.label(['数据透视表连接','PivotTable connections'])+' ('+name+')',
    async selected=>{
      const changes=reports.flatMap((report,index)=>{
        const connected=selected.includes(index);
        return report.checked===connected?[]:[{connected,report}];
      });
      // Add new consumers before detaching the last old one.
      const commands=changes.sort((a,b)=>Number(b.connected)-Number(a.connected)).map<SingleEdit>(({connected,report})=>({
        kind:'sheet.setPivotConnections',sheetId:stringValue(report.sheetId),pivotId:stringValue(report.pivotId),
        connections:[{cachePart:stringValue(source.cachePart),connected}],
      }));
      if(commands.length)await tools.dispatch(transaction(commands));
    },selected=>({
      disabled:!selected.length,
      message:selected.length?tools.label(['筛选将同步到 '+selected.length+' 张同源数据透视表。','Filtering affects '+selected.length+' PivotTable(s) sharing the source.']):
        tools.label(['请至少保留一个连接的数据透视表。','Keep at least one connected PivotTable.']),
    }));
  const header=element('div','sheet-slicer-columns');
  header.append(element('span','',tools.label(['名称','Name'])),element('span','',tools.label(['工作表','Worksheet'])));
  picker.list.append(header);
  picker.populate(reports);
}

export function openFilterConnections(tools:SheetTools,anchor:HTMLElement,sheetId:string,table:Fields){
  const links=records(table.connections);
  const options=links.map(link=>({name:stringValue(link.name),detail:isList(link.refs)?link.refs.join('、'):'',
    soleReport:isList(link.refs)&&link.refs.length===1,checked:isList(link.refs)&&link.refs.includes(table.name)}));
  const picker=slicerDialog(tools.app,anchor,'pivot-connections',tools.label(['筛选器连接','Filter connections'])+' ('+table.name+')',
    async selected=>{
      const connections=options.flatMap((row,index)=>row.checked===selected.includes(index)?[]:
        [{cachePart:stringValue(itemAt(links, index).cachePart),connected:selected.includes(index)}]);
      if(connections.length)await tools.dispatch({kind:'sheet.setPivotConnections',sheetId,pivotId:stringValue(table.id),connections});
    },selected=>{
      const last=options.findIndex((row,i)=>row.checked&&!selected.includes(i)&&row.soleReport);
      return {disabled:last>=0,message:last>=0?tools.label(['请先为该切片器连接另一张同源透视表。','Connect this slicer to another PivotTable first.']):
        tools.label(['勾选的切片器将同步筛选当前透视表。','Checked slicers also filter this PivotTable.'])};
    });
  picker.populate(options);
}
