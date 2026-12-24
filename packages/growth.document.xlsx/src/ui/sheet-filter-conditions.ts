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
import type { EditOf } from './sheet-workbench.js';
import { xlsxSerialToDateTime } from '@mokrew/xlsx-shared/date-serial';
import { button, element, input, type MenuAction } from '@mokrew/workbench/ui/elements';
import { parseSheetDateEntry } from './sheet-date-entry.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';
type Criteria = NonNullable<EditOf<'sheet.setAutoFilterColumn'>['criteria']>;
import type { FilterCriteria, WorksheetFilterChoices } from './sheet-filter-tools.js';

type Options = {
  app:Workbench; anchor:HTMLElement; label:(zh:string,en:string)=>string;
  column:string; model:WorksheetFilterChoices; criteria?:FilterCriteria;
  commit:(next:Criteria)=>Promise<void>;
};

function localDate() {
  const d=new Date();
  return [d.getFullYear(),String(d.getMonth()+1).padStart(2,'0'),String(d.getDate()).padStart(2,'0')].join('-');
}

function dialog(options:Options,title:string,content:HTMLElement,read:()=>Criteria) {
  const {app,anchor,label:t,commit}=options;
  const panel=element('div','menu worksheet-filter-dialog');
  panel.setAttribute('role','dialog');
  panel.setAttribute('aria-label',title);
  const form=element('form');
  const warning=element('div','worksheet-filter-warning');
  warning.setAttribute('role','alert');
  const buttons=element('div','actions');
  const apply=element('button','primary-button',t('确定','Apply'));
  apply.type='submit';
  buttons.append(button(t('取消','Cancel'),()=>app.popups.close(true),undefined,'flat-button'),apply);
  form.append(content,warning,buttons);
  form.onsubmit=event=>{
    event.preventDefault();
    if(apply.disabled)return;
    let next:Criteria;
    try{next=read()}
    catch(error){warning.textContent=error instanceof Error?error.message:String(error);return}
    apply.disabled=true;
    app.act(async()=>{
      try{
        await commit(next);
        if(panel.isConnected)app.popups.close();
      }finally{apply.disabled=false}
    });
  };
  panel.append(element('strong','',title),element('div','worksheet-filter-title',t('显示行　','Show rows for ')+options.column),form);
  anchor.focus({preventScroll:true});
  app.popups.open(anchor,panel);
  content.querySelector<HTMLInputElement>('input:not([type=radio])')?.focus();
}

function rank(options:Options) {
  const {label:t,criteria}=options;
  const row=element('div','worksheet-filter-rank');
  const direction=element('select'),unit=element('select');
  const amount=input(t('排名数量','Rank size'),String(criteria?.kind==='top10'?criteria.value:10),'number');
  direction.setAttribute('aria-label',t('排名方向','Ranking'));
  direction.append(new Option(t('最大','Top'),'top'),new Option(t('最小','Bottom'),'bottom'));
  direction.value=criteria?.top===false?'bottom':'top';
  unit.setAttribute('aria-label',t('排名单位','Rank units'));
  unit.append(new Option(t('项','Items'),'items'),new Option(t('百分比','Percent'),'percent'));
  unit.value=criteria?.percent?'percent':'items';
  amount.required=true;
  amount.min='1';
  amount.step='1';
  const limit=()=>{amount.max=unit.value==='percent'?'100':'500'};
  unit.onchange=limit;
  limit();
  row.append(direction,amount,unit);
  dialog(options,t('自动筛选前十项','Top 10 AutoFilter'),row,()=>({
    kind:'top10',value:amount.valueAsNumber,top:direction.value==='top',percent:unit.value==='percent'
  }));
}

function criteriaChoices(type:WorksheetFilterChoices['columnType'],t:Options['label']) {
  const choices=[
    ['equal',t('等于','Equals')],['notEqual',t('不等于','Does not equal')],
    ['greaterThan',type==='date'?t('之后','After'):t('大于','Greater than')],
    ['greaterThanOrEqual',type==='date'?t('在以下日期之后或与之相同','On or after'):t('大于或等于','Greater than or equal to')],
    ['lessThan',type==='date'?t('之前','Before'):t('小于','Less than')],
    ['lessThanOrEqual',type==='date'?t('在以下日期之前或与之相同','On or before'):t('小于或等于','Less than or equal to')],
  ] as const;
  return type!=='text'?choices:[...choices,
    ['begins',t('开头是','Begins with')],['notBegins',t('开头不是','Does not begin with')],
    ['ends',t('结尾是','Ends with')],['notEnds',t('结尾不是','Does not end with')],
    ['contains',t('包含','Contains')],['excludes',t('不包含','Does not contain')]] as const;
}

function comparison(options:Options,mode:string) {
  const {label:t,model,criteria}=options;
  const type=model.columnType??'text';
  const content=element('div','worksheet-filter-comparison');
  content.dataset.type=type;
  const prior=criteria?.kind==='custom'?criteria.conditions:undefined;
  const between=mode==='between';
  const custom=mode==='custom';
  const dateLabel=(key:string)=>{
    if(!key||type!=='date')return key;
    if(/^\d{4}-\d\d-\d\d/u.test(key))return key.slice(0,10);
    try{
      const date=xlsxSerialToDateTime(Number(key),model.dateSystem??'1900');
      if(date.kind==='timeOnly')return key;
      return [String(date.year).padStart(4,'0'),String(date.month).padStart(2,'0'),String(date.day).padStart(2,'0')].join('-');
    }catch{return key}
  };
  const values=element('datalist');
  values.id='worksheet-filter-comparison-values';
  for(const choice of model.choices.slice(0,1000)){
    if(!choice.key)continue;
    const item=new Option(choice.label,dateLabel(choice.key));
    values.append(item);
  }
  function condition(second:boolean) {
    const row=element('div','worksheet-filter-pair');
    const operator=element('select');
    operator.setAttribute('aria-label',second?t('第二个条件','Second condition'):t('第一个条件','First condition'));
    if(second)operator.append(new Option(t('无','None'),''));
    for(const [key,caption] of criteriaChoices(type,t))operator.append(new Option(caption,key));
    const original=prior?.[Number(second)];
    operator.value=between?(second?'lessThanOrEqual':'greaterThanOrEqual'):
      custom?(original?.operator??(second?'':'equal')):second?'':mode;
    const field=input(second?t('第二个值','Second value'):t('第一个值','First value'));
    field.placeholder=type==='date'?'YYYY-MM-DD':'';
    field.setAttribute('list',values.id);
    if(type==='number')field.inputMode='decimal';
    if(type==='date')field.type='date';
    if((custom||between)&&original?.operator===operator.value)field.value=dateLabel(original.value??'');
    field.oninput=()=>{if(!operator.value&&field.value)operator.value='equal'};
    operator.onchange=()=>{if(!operator.value)field.value=''};
    row.append(operator,field);
    content.append(row);
    return ()=>{
      const key=operator.value;
      if(!key)return;
      const raw=field.value;
      if(type==='number'&&(!raw.trim()||!Number.isFinite(Number(raw))))throw new Error(t('请输入有效数字。','Enter a valid number.'));
      if(type==='date'){
        const date=parseSheetDateEntry(raw,'year-month-day',model.dateSystem??'1900');
        if(!date)throw new Error(t('请输入有效的年、月、日。','Enter a valid date.'));
        return {operator:key,value:String(date.value)};
      }
      if(type==='text'&&['begins','notBegins','ends','notEnds','contains','excludes'].includes(key)){
        if(!raw)throw new Error(t('请输入筛选文字。','Enter filter text.'));
        const before=['begins','notBegins'].includes(key)?'':'*';
        const after=['ends','notEnds'].includes(key)?'':'*';
        return {operator:['notBegins','notEnds','excludes'].includes(key)?'notEqual':'equal',value:before+raw+after};
      }
      return {operator:key,value:type==='number'?raw.trim():raw};
    };
  }
  const first=condition(false);
  const connector=element('div','worksheet-filter-join');
  const radio=(label:string,checked:boolean)=>{
    const option=element('input');
    option.type='radio';
    option.name='condition-join';
    option.checked=checked;
    const wrapper=element('label');
    wrapper.append(option,label);
    connector.append(wrapper);
    return option;
  };
  const useOr=custom&&prior?.length===2&&criteria?.and===false;
  const and=radio(t('与','And'),!useOr);
  radio(t('或','Or'),useOr);
  content.append(connector);
  const second=condition(true);
  content.append(values);
  if(type==='text')content.append(element('small','muted',t('用 ? 代表单个字符，* 代表任意多个字符，~ 转义。','Use ? for one character, * for any sequence and ~ to escape.')));
  dialog(options,t('自定义自动筛选方式','Custom AutoFilter'),content,()=>{
    const a=first(),b=second();
    if(!a)throw new Error(t('请选择第一个条件。','Choose a first condition.'));
    return {kind:'custom',and:and.checked,conditions:b?[a,b]:[a]};
  });
}

export function filterConditions(options:Options):MenuAction[] {
  const {app,label:t,model,commit}=options;
  const type=model.columnType??'text';
  const items:MenuAction[]=[];
  function compare(key:string,caption:string,separated=false){
    items.push({label:caption,separated,run:()=>comparison(options,key)});
  }
  for(const [key,caption] of criteriaChoices(type,t)){
    if(type==='text'&&!['equal','notEqual','begins','ends','contains','excludes'].includes(key))continue;
    if(type==='date')continue;
    compare(key,caption,['greaterThan','begins'].includes(key));
  }
  if(type==='date'){
    compare('equal',t('等于','Equals'));
    compare('lessThan',t('之前','Before'),true);
    compare('greaterThan',t('之后','After'));
  }
  if(type!=='text')compare('between',t('介于','Between'));
  const dynamic=(key:string,label:string,separated=false):MenuAction=>({
    label,separated,run:()=>app.act(()=>commit({kind:'dynamic',type:key,asOf:localDate()}))
  });
  if(type==='number'){
    items.push({label:t('前十项…','Top 10…'),separated:true,run:()=>rank(options)},
      dynamic('aboveAverage',t('高于平均值','Above average')),dynamic('belowAverage',t('低于平均值','Below average')));
  }
  compare('custom',t('自定义筛选','Custom filter'),true);
  return items;
}
