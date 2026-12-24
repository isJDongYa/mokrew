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
import { itemAt, type Fields } from '@mokrew/contracts/field-values';
import { isNumberList, isStringList, nullableNumber, recordsOf, textFields } from './sheet-inputs.js';
import { button, element, icon, input } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Axis='row'|'column'|'value'|'filter';
type Field={index:number;name:string;numeric:boolean};
export type QueryReport={
  id:string;name:string;range:string;records:number;fields:Field[];query:true;digest:string;
  rows:number|null;columns:number|null;values:number|null;subtotal:string;
  filter:number|null;selected:number[]|null;filterItems:string[];
};
function isQueryReport(value: Fields): value is QueryReport {
  return value.query === true && textFields(value,'id','name','range','digest','subtotal')
    && typeof value.records === 'number' && isStringList(value.filterItems)
    && [value.rows,value.columns,value.values,value.filter].every(nullableNumber)
    && (value.selected === null || isNumberList(value.selected))
    && recordsOf(value.fields, field => typeof field.index === 'number'
      && typeof field.name === 'string' && typeof field.numeric === 'boolean');
}

export function queryReport(value: Fields) {
  if (!isQueryReport(value)) throw new Error('Invalid query PivotTable report');
  return value;
}

type Layout=Record<Axis,number|null>&{subtotal:string;selected:number[]|null};

export function openQueryPivotFilter(app:Workbench,anchor:HTMLElement,read:(signal:AbortSignal)=>Promise<QueryReport>,
    apply:(report:QueryReport,queryFields:Layout)=>Promise<void>){
  const t=(zh:string,en:string)=>officeLabel(app,[zh,en] as Caption);
  const controller=new AbortController();
  const root=element('div','menu form-popover sheet-query-filter');
  root.setAttribute('role','dialog');root.ariaLabel=t('报表筛选','Report filter');
  const status=element('span','muted',t('正在读取字段…','Reading field…'));
  status.setAttribute('role','status');root.append(status);
  app.popups.open(anchor.getBoundingClientRect(),root,true,false,'bottom',()=>controller.abort());
  function failed(error:unknown){
    status.textContent=error instanceof Error?error.message:String(error);
    root.inert=false;
  }
  void read(controller.signal).then(report=>{
    if(controller.signal.aborted)return;
    if(!report.query||report.filter===null||!report.filterItems.length)
      throw Error(t('此报表没有可编辑的本地筛选项。','This report has no editable local filter.'));
    const search=input(t('搜索筛选项','Search members'),'','search');
    const members=element('div','sheet-pivot-filter-members');
    const items=report.filterItems.map((name,index)=>({name,index})).sort((a,b)=>a.name.localeCompare(b.name,undefined,{numeric:true}));
    const selected=new Set(report.selected??items.map(x=>x.index));
    const controls=element('div','sheet-data-actions');
    const cancel=button(t('取消','Cancel'),()=>app.popups.close());
    const ok=button(t('确定','OK'),()=>{
      const next=selected.size===items.length?null:items.filter(x=>selected.has(x.index)).map(x=>x.index);
      if(JSON.stringify(next)===JSON.stringify(report.selected)){app.popups.close();return}
      root.inert=true;
      void apply(report,{row:report.rows,column:report.columns,value:report.values,subtotal:report.subtotal,
        filter:report.filter,selected:next}).then(()=>{if(!controller.signal.aborted)app.popups.close()}).catch(failed);
    },undefined,'primary');
    controls.append(ok,cancel);
    const create=(name:string)=>{
      const label=element('label');
      const check=element('input');check.type='checkbox';check.ariaLabel=name;
      label.append(check,element('span','',name));return {label,check};
    };
    const all=create(t('(全部)','(All)'));
    let visible=items;
    function sync(){
      const count=visible.reduce((n,i)=>n+Number(selected.has(i.index)),0);
      all.check.checked=!!count&&count===visible.length;
      all.check.indeterminate=count!==0&&count!==visible.length;
      all.check.disabled=!visible.length;ok.disabled=!selected.size;
      status.textContent=visible.length?'':t('没有匹配项','No matches');
    }
    function render(){
      const term=search.value.trim().toLocaleLowerCase();
      visible=items.filter(x=>x.name.toLocaleLowerCase().includes(term));
      members.replaceChildren();
      let count=0;
      function append(){
        for(const {name,index} of visible.slice(count,count+120)){
          const entry=create(name);entry.check.checked=selected.has(index);
          entry.check.onchange=()=>{if(entry.check.checked)selected.add(index);else selected.delete(index);sync()};
          members.append(entry.label);
        }
        count+=120;
      }
      members.onscroll=()=>{if(count<visible.length&&members.scrollHeight-members.scrollTop-members.clientHeight<60)append()};
      append();sync();
    }
    search.oninput=render;
    all.check.onchange=()=>{
      for(const {index} of visible){if(all.check.checked)selected.add(index);else selected.delete(index)}
      render();
    };
    root.replaceChildren(search,all.label,members,status,controls);render();
    root.style.maxHeight='';search.focus();
  }).catch(failed);
}

export function mountQueryPivot(app:Workbench,panel:HTMLElement,model:QueryReport,close:()=>void,
    save:(layout:Layout)=>Promise<void>,signal:AbortSignal){
  const t=(zh:string,en:string)=>officeLabel(app,[zh,en] as Caption);
  const layout:Layout={row:model.rows,column:model.columns,value:model.values,subtotal:model.subtotal,
    filter:model.filter??null,selected:model.selected??null};
  const axes:[Axis,string][]=[['filter',t('筛选器','Filters')],['column',t('列','Columns')],
    ['row',t('行','Rows')],['value',t('值','Values')]];
  const operations=[['sum',t('求和','Sum')],['average',t('平均值','Average')],['count',t('计数','Count')],
    ['countNums',t('数值计数','Count numbers')],['min',t('最小值','Min')],['max',t('最大值','Max')]] as const;
  const title=t('数据透视表','PivotTable');
  panel.classList.add('sheet-query-fields');
  panel.setAttribute('aria-label',title);
  panel.dataset.queryReport=model.id;
  const heading=element('header');
  heading.append(element('strong','',title),button(t('关闭字段列表','Close field list'),close,'x'));
  const header=element('strong','',t('字段列表','Field list'));
  const prompt=element('span','muted',t('将字段拖动至数据透视表区域','Drag fields into the PivotTable areas'));
  const search=input(t('搜索字段','Search fields'),'','search');
  const list=element('div','sheet-query-choices');
  const targets=element('div','sheet-query-zones');
  const status=element('span','sheet-query-warning');
  status.setAttribute('role','status');
  const hint=element('span','muted',model.name+' · '+model.range+' · '+model.records+t(' 条缓存记录',' cached records'));
  let busy=false;
  async function change(next:Layout){
    if(busy||signal.aborted||JSON.stringify(next)===JSON.stringify(layout))return;
    busy=true;panel.inert=true;
    try{
      await save(next);
    }catch(error){
      if(!signal.aborted)status.textContent=error instanceof Error?error.message:String(error);
    }finally{busy=false;panel.inert=false}
  }
  const current=(index:number)=>axes.find(([axis])=>layout[axis]===index)?.[0];
  function assign(axis:Axis,index:number|null){
    if(layout[axis]===index)return;
    const next={...layout};
    if(index!==null){
      const old=current(index);
      if(old)next[old]=null;
      if(axis==='value')next.subtotal=model.fields[index]?.numeric?'sum':'count';
    }
    next[axis]=index;
    if(next.filter!==layout.filter)next.selected=null;
    void change(next);
  }
  const sorted=model.fields.slice().sort((a,b)=>a.name.localeCompare(b.name,undefined,{numeric:true}));
  const mime='application/x-mokrew-query-field';
  for(const item of sorted){
    const {name,index,numeric}=item;
    const label=element('label');
    label.dataset.queryField=String(index);
    label.draggable=true;
    label.ondragstart=event=>event.dataTransfer?.setData(mime,String(index));
    const check=element('input');check.type='checkbox';check.ariaLabel=name;
    check.checked=!!current(index);
    check.onchange=()=>{
      // Keep the last committed state visible until the revision succeeds.
      check.checked=!!current(index);
      const old=current(index);
      if(old){assign(old,null);return}
      const order:Axis[]=numeric?['value','row','column','filter']:['row','column','filter','value'];
      const free=order.find(axis=>layout[axis]===null);
      if(free)assign(free,index);
      else status.textContent=t('请选择要替换的字段区域，或先移出一个字段。',
        'Choose an area to replace or remove a field first.');
    };
    label.append(icon('grip-vertical'),check,element('span','',name));
    list.append(label);
  }
  search.oninput=()=>{
    for(const row of list.querySelectorAll('label'))row.hidden=!row.textContent?.toLocaleLowerCase().includes(search.value.trim().toLocaleLowerCase());
  };
  for(const [axis,name] of axes){
    const box=element('label');box.dataset.queryAxis=axis;
    const choice=element('select');choice.ariaLabel=name+t('字段',' field');
    choice.add(new Option(t('无','None'),''));
    for(const field of sorted)choice.add(new Option(field.name,String(field.index)));
    const before=layout[axis]===null?'':String(layout[axis]);
    choice.value=before;
    if(before){
      box.draggable=true;
      box.ondragstart=event=>event.dataTransfer?.setData(mime,before);
    }
    choice.onchange=()=>{
      const next=choice.value;choice.value=before;
      assign(axis,next===''?null:Number(next));
    };
    box.ondragover=event=>{
      if(event.dataTransfer?.types.includes(mime)){
        event.preventDefault();box.toggleAttribute('data-drop-target',true);
      }
    };
    box.ondragleave=()=>box.removeAttribute('data-drop-target');
    box.ondrop=event=>{
      event.preventDefault();box.removeAttribute('data-drop-target');
      const raw=event.dataTransfer?.getData(mime);
      if(raw&&model.fields.some(f=>String(f.index)===raw))assign(axis,Number(raw));
    };
    box.append(element('span','',axis==='value'?'Σ  '+name:name),choice);
    targets.append(box);
  }
  // Member positions are cache indexes. In particular, index zero is a
  // valid item, and the empty option represents the entire source.
  const page=element('div','sheet-query-page');
  page.hidden=layout.filter===null;
  if(layout.filter!==null){
    const picker=button(t('报表筛选项','Report filter items'),()=>openQueryPivotFilter(app,picker,async()=>model,
      (_,next)=>change(next)));
    picker.textContent=!layout.selected?t('(全部)','(All)'):layout.selected.length===1?
      itemAt(model.filterItems, itemAt(layout.selected, 0)):t('(多项)','(Multiple items)');
    picker.append(icon('chevron-down'));
    page.append(element('span','',itemAt(model.fields, layout.filter).name),picker);
  }
  const summary=element('select');summary.ariaLabel=t('值汇总方式','Summarize values by');
  for(const [value,title] of operations)summary.add(new Option(title,value));
  summary.value=layout.subtotal;
  summary.disabled=layout.value===null;
  summary.onchange=()=>{
    const subtotal=summary.value;summary.value=layout.subtotal;void change({...layout,subtotal});
  };
  const reset=button(t('清空字段','Clear fields'),()=>void change({row:null,column:null,value:null,
    filter:null,selected:null,subtotal:'sum'}));
  reset.disabled=axes.every(([axis])=>layout[axis]===null);
  const footer=element('footer');footer.append(summary,reset);
  panel.replaceChildren(heading,header,prompt,search,list,element('strong','',t('数据透视表区域','PivotTable areas')),
    targets,page,footer,hint,status);
}
