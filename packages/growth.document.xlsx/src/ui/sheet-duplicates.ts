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
import { readCellMatrix, readRemovalEdits } from './sheet-planned-edits.js';
import type { SingleEdit, SheetTools, SheetSelection } from './sheet-workbench.js';
import { itemAt, isList, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { isSheetList } from './sheet-inputs.js';
import {sheetColumn, sheetRange} from '@mokrew/document/sheet-layout';
import { button, element, input, type MenuAction } from '@mokrew/workbench/ui/elements';

import type {RangePicker} from './sheet-page-setup.js';
import {gridPickButton} from './sheet-tool-controls.js';

type Method='highlight'|'clearHighlight'|'count'|'restrict'|'clearRestriction'|'remove';
type Read=(fields:Fields)=>Promise<Fields>;
type Options={
  tools:SheetTools; selected:()=>SheetSelection|undefined; read:Read; pick:RangePicker;
  preview:(range:string)=>(()=>void)|undefined; sheets:Fields[]; locked:boolean;
};
function option(label:string,checked=false) {
  const box=input(label,'','checkbox');
  box.checked=checked;
  const row=element('label','sheet-duplicate-option');
  row.append(box,element('span','',label));
  return {box,row};
}
const message=(error:unknown)=>error instanceof Error?error.message:String(error);
const absolute=(range:string)=>'='+range.replace(/([A-Z]+)(\d+)/gu,'$$$1$$$2');

function reference(area:NonNullable<ReturnType<typeof sheetRange>>){
  const cell=(p:typeof area.start)=>sheetColumn(p.column)+p.row;
  const first=cell(area.start),last=cell(area.end);
  return first===last?first:first+':'+last;
}

export function sheetDuplicates({tools,selected,read,pick,preview,sheets,locked}:Options) {
  const app=tools.app;
  const t=(zh:string,en:string)=>tools.label([zh,en]);
  const ok=t('确定','OK'),cancel=t('取消','Cancel');
  const current=selected();
  const unavailable=!current||(current.ranges?.length??1)>1;
  const writable=!unavailable&&current?.writable!==false;
  const matches=(before:SheetSelection)=>{
    const now=selected();
    return now?.sheet===before.sheet && now.range===before.range && now.cell===before.cell && (now.ranges?.length??1)===1;
  };
  async function dispatch(selection:SheetSelection,book:Fields,commands:SingleEdit[]) {
    await read({view:'sheet-organization',expected:book.expected});
    if(!matches(selection))throw new Error(t('选区已变化，请重新打开。','Selection changed. Please reopen.'));
    if(commands.length)await tools.dispatch(commands.length===1?itemAt(commands, 0):{kind:'document.batch',commands});
  }
  function dialog(title:string,box:HTMLElement,height:number,cleanup?:()=>void) {
    box.setAttribute('role','dialog');
    box.setAttribute('aria-label',title);
    box.prepend(element('strong','sheet-duplicate-title',title));
    const rect=new DOMRect(Math.max(8,(innerWidth-380)/2),Math.max(8,(innerHeight-height)/2),0,0);
    app.popups.open(rect,box,true,false,'bottom',cleanup);
  }
  async function start(action:Method){
    const selection=selected();
    if(!selection||(selection.ranges?.length??1)>1)return;
    const {sheet,range}=selection;
    const book=await read({view:'sheet-organization'});
    if(!matches(selection))return;
    if(action==='remove')return removeRows(selection,book);
    const english=!app.language.startsWith('zh');
    const plan=(range:string,exact=false)=>read({view:'duplicateCells',action,range,sheetId:sheet,exact,english});
    if(action==='clearHighlight'||action==='clearRestriction'){
      return dispatch(selection,book,readRemovalEdits((await plan(range)).commands ?? []));
    }
    const count=action==='count',restrict=action==='restrict';
    const title=count?t('统计重复次数','Count duplicates'):restrict?t('拒绝重复输入','Reject duplicate entries'):
      t('高亮显示重复值','Highlight duplicates');
    const panel=element('div','menu sheet-local-dialog sheet-duplicate-dialog');
    const form=element('form');
    const initial=absolute(range);
    const source=input(t('源范围','Source range'),initial);
    const chart=option(t('将统计内容生成图表插入','Include a chart of the counts'),true);
    const exact=option(t('精确匹配15位以上的长数字','Match long numbers exactly'));
    const intro=element('p','',count?t('以下区域中如果存在重复的单元格，将会统计重复内容并插入新工作表中。',
      'Count repeated values in this range and insert the results in a new worksheet.'):
      restrict?t('在以下区域输入内容时，如果出现重复，则提醒检查输入内容的正确性。','Warn when a duplicate is entered in this range.'):
      t('以下区域中如果存在重复的单元格，这些单元格将被标记成橙色背景。','Mark all occurrences of duplicate values with an orange background.'));
    form.append(intro);
    if(count)form.append(chart.row);
    if(!restrict)form.append(exact.row);
    else form.append(element('span','muted',t('请选择单个区域','Select one continuous range')));
    const entry=element('div','sheet-duplicate-source');
    entry.append(source,gridPickButton(app,panel,source,pick));
    const feedback=element('div','sheet-duplicate-notice');
    feedback.setAttribute('role','alert');
    const actions=element('div','sheet-settings-actions');
    const submit=element('button','primary-button',ok);
    submit.type='submit';
    const back=button(cancel,()=>app.popups.close(true));
    actions.append(back,submit);
    form.append(entry,feedback,actions);
    panel.append(form);
    let replacing=false,busy=false;
    const showWarning=(value:boolean)=>{
      replacing=value;
      intro.hidden=entry.hidden=value;
      form.querySelector('span.muted')?.toggleAttribute('hidden',value);
      feedback.textContent=value?t('该区域存在数据有效性，继续操作将修改该区域的验证规则。',
        'This range already has validation. Continuing will replace the rules in this range.'):'';
      (value?back:source).focus();
    };
    source.onchange=()=>{
      const area=sheetRange(source.value.trim().replace(/^=/u,'').replaceAll('$','').toUpperCase());
      if(area&&!area.sheet)source.value=absolute(reference(area));
    };
    form.onsubmit=async event=>{
      event.preventDefault();
      if(busy)return;
      const area=sheetRange(source.value.trim().replace(/^=/u,'').replaceAll('$','').toUpperCase());
      if(!area||area.sheet!==undefined||count&&!reference(area).includes(':')){
        feedback.textContent=t('请选择有效的区域。','Select a valid range.');source.focus();return;
      }
      busy=true;submit.disabled=true;
      try{
        const result=await plan(reference(area),exact.box.checked);
        if(!panel.isConnected)return;
        if(restrict&&result.replace&&!replacing){showWarning(true);return}
        const commands:SingleEdit[]=readRemovalEdits(result.commands ?? []);
        if(count){
          if(!isSheetList(result.values)||!result.values.length||!result.values.every(isSheetList)){
            feedback.textContent=t('没有找到重复项。','No duplicates found.');return;
          }
          const names=new Set(sheets.map(s=>stringValue(s.name).toLocaleLowerCase()));
          const base=t('重复项统计','Duplicate counts');
          let name=base;
          for(let i=2;names.has(name.toLocaleLowerCase());i++)name=base+'('+i+')';
          const values=[[t('重复项','Value'),t('重复计数','Count')],...readCellMatrix(result.values)];
          const id=stringValue(book.nextSheetId);
          let width=14;
          for(const row of values){
            if(width>=48)break;
            width=Math.max(width,Math.min(48,String(row[0]).slice(0,48).replace(/[^\x00-\xff]/gu,'aa').length+3));
          }
          commands.push({kind:'workbook.addSheet',name},{kind:'sheet.setRange',sheet:id,startCell:'A1',values},
            {kind:'sheet.setColumnProperties',sheetId:id,min:1,max:1,width,bestFit:false},
            {kind:'sheet.setColumnProperties',sheetId:id,min:2,max:2,width:12,bestFit:false});
          if(chart.box.checked){
            const prefix="'"+name+"'!";
            commands.push({kind:'sheet.addChart',sheetId:id,name:t('重复计数','Count'),title:t('重复计数','Count'),
              chartType:'pie',legend:true,showPercentLabels:true,categoriesFormula:prefix+'$A$2:$A$'+values.length,
              valuesFormula:prefix+'$B$2:$B$'+values.length,seriesNameFormula:prefix+'$B$1',
              anchor:{kind:'oneCell',from:{row:1,column:3},width:440,height:254}});
          }
        }
        await dispatch(selection,book,commands);
        if(panel.isConnected)app.popups.close(true);
      }catch(error){feedback.textContent=message(error)}
      finally{busy=false;submit.disabled=false}
    };
    dialog(title,panel,count?260:226);
    source.focus();source.select();
  }
  async function removeRows(selection:SheetSelection,book:Fields){
    const {sheet,cell}=selection;
    const scope=await read({view:'selection-sort',sheet,ranges:[selection.range],cell,sortDialog:true});
    if(!matches(selection))return;
    if(scope.blocked)throw new Error(t('选区跨越表格边界。','The selection crosses a table boundary.'));
    const owner=records(sheets.find(s=>s.id===sheet)?.tables).find(item=>item.range===scope.range);
    const range=stringValue(owner?.range??(selection.range.includes(':')?scope.range:scope.expanded||scope.range));
    const area=sheetRange(range);
    if(!area)throw new Error(t('请选择要比较的记录。','Select the records to compare.'));
    const title=t('删除重复项','Remove duplicates');
    const panel=element('div','menu sheet-local-dialog sheet-duplicate-dialog sheet-duplicate-remove');
    const form=element('form');
    const source=input(t('源范围','Source range'),range);
    source.readOnly=true;
    const labels=option(t('数据包含标题','My data has headers'),!!scope.hasHeader);
    const list=element('div','sheet-duplicate-keys');
    const all=option(t('全选','Select all'),true);
    list.append(all.row);
    const columns=Array.from({length:area.end.column-area.start.column+1},(_,index)=>{
      const opt=option('',true);
      opt.box.dataset.dataKeyColumn=String(index+1);
      list.append(opt.row);
      return opt;
    });
    const status=element('div','sheet-duplicate-feedback');
    status.setAttribute('role','status');
    const actions=element('div','sheet-settings-actions');
    const submit=element('button','primary-button',title);
    submit.type='submit';
    actions.append(button(cancel,()=>app.popups.close(true)),submit);
    form.append(element('span','',t('请选择一个或多个包含重复项的列','Choose columns to compare')),source,labels.row,list,status,actions);
    panel.append(form);
    let version=0,busy=false;
    let ready:{fields:{sheetId:string;range:string;hasHeader:boolean;columns:number[]};removed:number;retained:number}|undefined;
    const showNames=(titles:unknown[])=>columns.forEach((entry,i)=>{
      const letter=sheetColumn(area.start.column+i);
      const name=labels.box.checked&&stringValue(titles[i])||t('列 ','Column ')+letter;
      if(entry.row.lastElementChild)entry.row.lastElementChild.textContent=name;
      entry.box.setAttribute('aria-label',name);
    });
    async function refresh(){
      if(busy)return;
      const generation=++version;
      ready=undefined;submit.disabled=true;
      const keys=columns.flatMap(({box},i)=>box.checked?[i+1]:[]);
      all.box.checked=keys.length===columns.length;
      all.box.indeterminate=keys.length>0&&keys.length<columns.length;
      if(!keys.length){
        status.textContent=t('请至少选择一列。','Select at least one column.');return;
      }
      status.textContent=t('正在统计…','Counting…');
      const fields={sheetId:sheet,range,hasHeader:labels.box.checked,columns:keys};
      try{
        const result=await read({view:'duplicateRows',...fields});
        if(generation!==version||!panel.isConnected)return;
        showNames(isList(result.headers)?result.headers:[]);
        const removed=Number(result.removed),retained=Number(result.retained);
        status.textContent=t('找到 '+removed+' 条重复项，删除后将保留 '+retained+' 条唯一项',
          removed+' duplicates found, '+retained+' unique records will remain.');
        ready={fields,removed,retained};
        submit.disabled=false;
      }catch(error){
        if(generation===version)status.textContent=message(error);
      }
    }
    all.box.onchange=()=>{for(const opt of columns)opt.box.checked=all.box.checked};
    form.onchange=()=>void refresh();
    form.onsubmit=async event=>{
      event.preventDefault();
      if(!ready||busy)return;
      const {fields,removed,retained}=ready;
      busy=true;submit.disabled=true;
      try{
        if(removed)await dispatch(selection,book,[{...fields,kind:'sheet.removeDuplicates'}]);
        if(panel.isConnected)app.popups.close(true);
        const done=element('div','menu sheet-local-dialog sheet-duplicate-dialog sheet-duplicate-result');
        const close=button(ok,()=>app.popups.close(true),undefined,'primary-button');
        const footer=element('div','sheet-settings-actions');
        footer.append(close);
        done.append(element('p','',removed?t('发现了 '+removed+' 个重复项，已将其删除，保留了 '+retained+' 个唯一值。',
          'Removed '+removed+' duplicate records. '+retained+' unique records remain.'):t('没有找到重复项。','No duplicates found.')),footer);
        dialog(title,done,162);
        close.focus();
      }catch(error){status.textContent=message(error);busy=false;submit.disabled=false}
    };
    const restore=preview(range);
    dialog(title,panel,392,()=>{version++;restore?.()});
    showNames([]);
    await refresh();
  }
  const launch=(method:Method)=>()=>app.act(()=>start(method));
  const menu:MenuAction[]=[
    {label:t('设置高亮重复项…','Highlight duplicates…'),icon:'highlighter',run:launch('highlight'),disabled:!writable},
    {label:t('清除高亮重复项','Clear duplicate highlighting'),icon:'eraser',run:launch('clearHighlight'),disabled:!writable},
    {label:t('统计重复次数…','Count duplicates…'),icon:'chart-pie',run:launch('count'),disabled:unavailable||locked},
    {label:t('拒绝录入重复项…','Reject duplicate entries…'),icon:'ban',separated:true,run:launch('restrict'),disabled:!writable},
    {label:t('清除拒绝录入限制','Clear duplicate restrictions'),icon:'shield-off',run:launch('clearRestriction'),disabled:!writable},
    {label:t('删除重复项','Remove duplicates'),icon:'list-filter',separated:true,run:launch('remove'),disabled:!writable},
  ];
  return {menu,remove:launch('remove')};
}
