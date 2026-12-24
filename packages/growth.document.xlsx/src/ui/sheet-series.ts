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
import { itemAt, records, type Fields } from '@mokrew/contracts/field-values';
import type { SingleEdit, SheetTools, SheetSelection } from './sheet-workbench.js';
import { readFillEdits } from './sheet-planned-edits.js';

import { button, element, input } from '@mokrew/workbench/ui/elements';
import {sheetRange} from '@mokrew/document/sheet-layout';

type Options = {
  tools:SheetTools;
  selected:()=>SheetSelection|undefined;
  grouped:()=>string[];
  read:(fields:Fields)=>Promise<Fields>;
};

export function seriesTools({tools,selected,grouped,read}:Options) {
  const app=tools.app;
  const t=(zh:string,en:string)=>tools.label([zh,en]);
  function show(title:string, selection:SheetSelection, width:number, height:number){
    const panel=element('div','menu sheet-local-dialog sheet-series-dialog');
    panel.setAttribute('role','dialog');
    panel.setAttribute('aria-label',title);
    panel.style.width='min('+width+'px, 94vw)';
    const form=element('form');
    const error=element('div','sheet-series-feedback');
    error.setAttribute('role','alert');
    const ok=element('button','primary-button',t('确定','OK'));
    ok.type='submit';
    const actions=element('div','sheet-settings-actions');
    actions.append(button(t('取消','Cancel'),()=>app.popups.close(true)),ok);
    panel.append(element('strong','sheet-series-title',title),form);
    const ensureSelection=()=>{
      const now=selected();
      if(!now||now.sheet!==selection.sheet||now.range!==selection.range||now.cell!==selection.cell||
          now.visibleRange!==selection.visibleRange||now.writable===false)
        throw new Error(t('选区已变化，请重新打开。','Selection changed. Please reopen.'));
    };
    const display=(apply:()=>Promise<void>)=>{
      let busy=false;
      form.onsubmit=async event=>{
        event.preventDefault();
        if(busy||ok.disabled)return;
        busy=ok.disabled=true;
        try{
          ensureSelection();
          await apply();
          if(panel.isConnected)app.popups.close(true);
        }catch(e){
          error.textContent=e instanceof Error?e.message:String(e);
          ok.disabled=!!form.querySelector(':invalid');
        }finally{busy=false}
      };
      form.append(error,actions);
      app.popups.open(new DOMRect(Math.max(8,(innerWidth-width)/2),Math.max(8,(innerHeight-height)/2),0,0),panel,true);
    };
    function choice(key:string,value:string,label:string,checked=false){
      const control=input(label,value,'radio');
      control.name=key;
      control.checked=checked;
      const row=element('label');
      row.append(control,element('span','',label));
      return {row,control};
    }
    const field=(label:string)=>{
      const block=element('fieldset');
      block.append(element('legend','',label));
      return block;
    };
    const value=(key:string)=>String(new FormData(form).get(key)??'');
    return {form,error,ok,ensureSelection,display,choice,field,value};
  }

  function openSeries(){
    const selection=selected();
    if(!selection)return;
    const range=selection.visibleRange??selection.range;
    const area=sheetRange(range);
    if(!area)return;
    const down=area.start.column===area.end.column&&area.start.row!==area.end.row;
    const dialog=show(t('序列','Series'),selection,476,284);
    const {form,field,choice,value,error,ok}=dialog;
    const settings=element('div','sheet-series-choices');
    const direction=field(t('序列产生在','Series in'));
    direction.append(choice('axis','row',t('行','Rows'),!down).row,choice('axis','column',t('列','Columns'),down).row);
    const trend=input(t('预测趋势','Trend'),'','checkbox');
    const row=element('label','sheet-series-trend');
    row.append(trend,element('span','',trend.placeholder));
    direction.append(row);
    const type=field(t('类型','Type'));
    const date=choice('mode','date',t('日期','Date'));
    const automatic=choice('mode','auto',t('自动填充','AutoFill'));
    type.append(choice('mode','linear',t('等差序列','Linear'),true).row,
      choice('mode','growth',t('等比序列','Growth')).row,date.row,automatic.row);
    const unit=field(t('日期单位','Date unit'));
    unit.append(choice('unit','day',t('日','Day'),true).row,choice('unit','weekday',t('工作日','Weekday')).row,
      choice('unit','month',t('月','Month')).row,choice('unit','year',t('年','Year')).row);
    settings.append(direction,type,unit);
    const step=input(t('步长值','Step value'),'1','number');
    const stop=input(t('终止值','Stop value'),'','number');
    const parameters=element('div','sheet-series-parameters');
    for(const control of [step,stop]){
      control.step='any';
      const label=element('label');
      label.append(element('span','',control.placeholder),control);
      parameters.append(label);
    }
    const preview=element('output','sheet-series-preview');
    preview.setAttribute('aria-live','polite');
    form.append(settings,parameters,preview);
    let generation=0;
    let plan:SingleEdit[]=[];
    let active:Promise<void>;
    const refresh=()=>{
      const current=++generation;
      const mode=value('mode');
      const auto=mode==='auto';
      trend.disabled=mode==='date'||auto;
      if(trend.disabled)trend.checked=false;
      automatic.control.disabled=date.control.disabled=trend.checked;
      unit.disabled=mode!=='date';
      step.disabled=auto||trend.checked;
      stop.disabled=auto;
      error.textContent=preview.textContent='';
      ok.disabled=true;
      plan=[];
      if(!step.disabled&&!step.value.trim()){
        error.textContent=t('请输入步长。','Enter a step value.');
        return;
      }
      const options={view:'selection-fill',sheet:selection.sheet,range,axis:value('axis'),mode,
        ...(mode==='date'&&{unit:value('unit')}),...(!step.disabled&&{step:step.valueAsNumber}),
        ...(!auto&&stop.value!==''&&{stop:stop.valueAsNumber}),trend:trend.checked,visibleOnly:!!selection.visibleRange};
      active=read(options).then(result=>{
        if(current!==generation||!form.isConnected)return;
        plan=readFillEdits(result.commands ?? []);
        const items=records(result.preview);
        preview.textContent=items.length?items.map(item=>item.cell+' '+item.value).join(' · '):
          result.written?t('填充 ','Fill ')+result.written+t(' 格',' cells'):t('请选择更多单元格或指定终止值。','Extend the selection or enter a stop value.');
        ok.disabled=!plan.length;
      }).catch((e: unknown)=>{if(current===generation)error.textContent=e instanceof Error?e.message:String(e)});
    };
    form.oninput=refresh;
    const initial=read({view:'sheet-organization'}).then(
      book=>({book}),(reason:unknown)=>({reason}),
    );
    dialog.display(async()=>{
      const number=generation;
      await active;
      const snapshot=await initial;
      if('reason' in snapshot)throw snapshot.reason;
      await read({view:'sheet-organization',expected:snapshot.book.expected});
      dialog.ensureSelection();
      if(!form.isConnected)return;
      if(number!==generation||!plan.length)
        throw new Error(t('参数已变化，请重新确认。','Options changed. Confirm the new preview.'));
      await tools.dispatch({kind:'document.batch',commands:plan});
    });
    refresh();
    step.focus();step.select();
  }

  function across(){
    const current=selected();
    const members=grouped();
    if(!current||!members.includes(current.sheet)||members.length<2)return;
    const dialog=show(t('填充成组工作表','Fill Across Worksheets'),current,286,194);
    const block=dialog.field(t('填充','Fill'));
    block.append(dialog.choice('paste','all',t('全部','All'),true).row,
      dialog.choice('paste','formulas',t('内容','Contents')).row,
      dialog.choice('paste','formats',t('格式','Formats')).row);
    dialog.form.append(block);
    dialog.display(async()=>{
      const now=grouped();
      if(members.length!==now.length||!members.every(id=>now.includes(id)))
        throw new Error(t('工作表组已更改，请重新选择。','The sheet group changed. Reopen the dialog.'));
      const paste=dialog.value('paste');
      if(paste!=='all'&&paste!=='values'&&paste!=='formats'&&paste!=='formulas')return;
      const commands=members.filter(id=>id!==current.sheet).map<SingleEdit>(destinationSheetId=>({
        kind:'sheet.copyRange',sourceSheetId:current.sheet,destinationSheetId,range:current.range,
        destinationCell:itemAt(current.range.split(':'),0),paste,
      }));
      await tools.dispatch({kind:'document.batch',commands});
    });
  }
  return {openSeries,across};
}
