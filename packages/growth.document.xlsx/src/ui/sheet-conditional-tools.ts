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
import { readRuleType, readRuleOperator, readVisual } from './sheet-planned-edits.js';
import type { SheetTools, SheetSelection } from './sheet-workbench.js';
import { optionalField, itemAt, type Fields } from '@mokrew/contracts/field-values';
import {sheetColumn,sheetRange} from '@mokrew/document/sheet-layout';
import { button, element, field, input, type MenuAction } from '@mokrew/workbench/ui/elements';

import type {RangePicker} from './sheet-page-setup.js';
import {conditionalGallery,conditionalSample,iconGroups,makeBar,makeIcons,makeScale,type VisualKind} from './sheet-conditional-gallery.js';

const visualTypes=['dataBar','colorScale','iconSet'] as const;
const abs=(ref:string)=>ref.replace(/\$?([A-Za-z]+)\$?(\d+)/gu,(_,letter:string,row:string)=>'$'+letter.toUpperCase()+'$'+row);
export function conditionalMenu(tools:SheetTools,anchor:HTMLElement,selected:()=>SheetSelection|undefined,pick:RangePicker,
  manage:()=>void,remove:(scope:string,area?:string)=>void,table?:string):MenuAction[] {
  const t=(zh:string,en:string)=>tools.label([zh,en]);
  const titles:Record<string,string>={
    greaterThan:t('大于','Greater than'),lessThan:t('小于','Less than'),between:t('介于','Between'),equal:t('等于','Equal to'),
    notEqual:t('不等于','Not equal'),notBetween:t('不介于','Not between'),greaterThanOrEqual:t('大于或等于','Greater than or equal'),
    lessThanOrEqual:t('小于或等于','Less than or equal'),containsText:t('文本中包含','Text that contains'),
    timePeriod:t('发生日期','A date occurring'),duplicateValues:t('重复值','Duplicate values'),uniqueValues:t('唯一值','Unique values'),
    top:t('前 10 项','Top 10'),topPct:t('前 10%','Top 10%'),bottom:t('后 10 项','Bottom 10'),bottomPct:t('后 10%','Bottom 10%'),
    above:t('高于平均值','Above average'),below:t('低于平均值','Below average'),
    dataBar:t('数据条','Data bars'),colorScale:t('色阶','Color scales'),iconSet:t('图标集','Icon sets'),
    expression:t('使用公式确定要设置格式的单元格','Use a formula to choose cells'),
  };
  const comparisons=['greaterThan','lessThan','between','equal','notEqual','notBetween','greaterThanOrEqual','lessThanOrEqual'];
  const highlight=[...comparisons.slice(0,4),'containsText','timePeriod','duplicateValues'];
  const ranking=['top','topPct','bottom','bottomPct','above','below'];
  const submit=(target:SheetSelection,{type,operator,visual,...rule}:Fields)=>tools.dispatch({kind:'sheet.setConditionalFormattingRule',sheetId:target.sheet,
      ranges:target.ranges?.length?target.ranges:[target.range],priority:1,stopIfTrue:false,formulas:[],...rule,
    type:readRuleType(type),...optionalField('operator',readRuleOperator(operator)),...optionalField('visual',readVisual(visual))});
  const edit=(initial:string,advanced=false)=>{
    const target=selected();
    if(!target)return;
    const destination=target;
    const caption=advanced?t('新建格式规则','New formatting rule'):titles[initial]??initial;
    const panel=element('dialog','sheet-settings sheet-local-dialog sheet-rule-dialog');
    panel.setAttribute('aria-label',caption);
    const form=element('form','sheet-local-body'),settings=element('div','sheet-rule-fields');
    const footer=element('div','sheet-settings-actions');
    const error=element('div','sheet-setup-error');error.setAttribute('role','alert');
    let restoring=false;
    panel.onclose=()=>{if(!restoring&&!panel.open)panel.remove()};
    const ok=button(t('确定','OK'),()=>{},undefined,'primary-button');ok.type='submit';
    const cancel=button(t('取消','Cancel'),()=>panel.close());
    footer.append(cancel,ok);
    const select=(name:string,items:readonly string[],labels?:string[])=>{
      const box=element('select');box.setAttribute('aria-label',name);
      for(const [i,id] of items.entries())box.add(new Option(labels?.[i]??titles[id]??id,id));
      return box;
    };
    const types=[...visualTypes,...comparisons,'containsText','timePeriod',...ranking,'duplicateValues','uniqueValues','expression'];
    const kind=select(t('规则类型','Rule type'),types);kind.value=initial;
    const paints=[
      [t('浅红填充色深红色文本','Light red fill with dark red text'),'#ffc7ce','#9c0006'],
      [t('黄填充色深黄色文本','Yellow fill with dark yellow text'),'#ffeb9c','#9c6500'],
      [t('绿填充色深绿色文本','Green fill with dark green text'),'#c6efce','#006100'],
      [t('浅红色填充','Light red fill'),'#ffc7ce'],[t('红色文本','Red text'),undefined,'#9c0006'],
      [t('自定义格式…','Custom format…')],
    ] as const;
    const formats=select(t('设置为','Format'),paints.map((_,i)=>String(i)),paints.map(([name])=>name));
    const style=element('div','sheet-rule-fields'),custom=element('div','sheet-rule-fields');
    const fill=input(t('填充颜色','Fill color'),'#dcebf6','color'),font=input(t('文字颜色','Font color'),'#194b72','color');
    custom.append(field(fill.ariaLabel??'',fill),field(font.ariaLabel??'',font));
    const sample=element('span','sheet-rule-example','AaBbCc 123');
    const format=()=>{
      const preset=itemAt(paints, Number(formats.value));
      const [,background,ink]=preset;
      return custom.hidden?{...(background&&{fill:background}),...(ink&&{color:ink})}:{fill:fill.value,color:font.value};
    };
    const paint=()=>{
      custom.hidden=Number(formats.value)!==paints.length-1;
      const f=format();
      sample.style.backgroundColor=f.fill??'';
      sample.style.color=f.color??'';
    };
    formats.onchange=paint;fill.oninput=font.oninput=paint;paint();
    style.append(field(formats.ariaLabel??'',formats),sample,custom);
    const choose=(input:HTMLInputElement)=>{
      const dock=element('div','sheet-setup-picker sheet-rule-picker');
      const ref=element('input');ref.readOnly=true;ref.value=input.value;
      restoring=true;panel.close();
      const finish=(accepted:boolean)=>{
        if(accepted)input.value=ref.value;
        restore?.();dock.remove();restoring=false;panel.showModal();input.focus();
      };
      dock.append(ref,button(t('确定','OK'),()=>finish(true)),button(t('取消','Cancel'),()=>finish(false)));
      document.body.append(dock);
      const restore=pick(raw=>{
        const area=sheetRange(raw);
        if(area)ref.value='='+abs(sheetColumn(area.start.column)+area.start.row);
      });
      if(!restore)finish(false);
    };
    const reference=(name:string,initial:string)=>{
      const control=input(name,initial);
      const row=element('div','sheet-rule-ref');
      const trigger=button(t('从网格选择','Pick from grid')+' · '+name,()=>choose(control),'scan');
      row.append(control,trigger);settings.append(row);return control;
    };
    const clean=(control:HTMLInputElement)=>{
      const value=control.value.trim().replace(/^=/u,'');
      if(!value)throw new Error(t('请输入比较值或公式。','Enter a comparison value or formula.'));
      return value;
    };
    let make:()=>Fields;
    function refresh(){
      error.textContent='';
      settings.oninput=null;settings.replaceChildren();
      const key=kind.value;
      style.hidden=visualTypes.some(type=>type===key);
      const threshold=Number.isFinite(Number(destination.value))?destination.value:'';
      if(comparisons.includes(key)||key==='expression'){
        const first=reference(key==='expression'?t('公式','Formula'):t('比较值','Comparison value'),key==='expression'?'':threshold);
        const two=key==='between'||key==='notBetween';
        if(two)settings.append(element('span','',t('到','to')));
        const second=two?reference(t('第二个比较值','Second comparison value'),threshold):undefined;
        make=()=>({...(key==='expression'?{type:key}:{type:'cellIs',operator:key}),formulas:[clean(first),...(second?[clean(second)]:[])]});
      }else if(key==='containsText'){
        const text=reference(t('文本中包含','Text that contains'),'');
        make=()=>{
          const needle=text.value;
          if(!needle.trim())throw new Error(t('请输入文本。','Enter text.'));
          if(needle.startsWith('='))return {type:'expression',formulas:['NOT(ISERROR(SEARCH('+clean(text)+','+destination.cell+')))']};
          const quoted=needle.replaceAll('"','""');
          return {type:key,operator:key,text:needle,formulas:['NOT(ISERROR(SEARCH("'+quoted+'",'+destination.cell+')))']};
        };
      }else if(key==='timePeriod'){
        const dates=select(t('日期范围','Date period'),['yesterday','today','tomorrow','last7Days','lastWeek','thisWeek','nextWeek','lastMonth','thisMonth','nextMonth'],
          [t('昨天','Yesterday'),t('今天','Today'),t('明天','Tomorrow'),t('过去 7 天','Last 7 days'),t('上周','Last week'),t('本周','This week'),
           t('下周','Next week'),t('上月','Last month'),t('本月','This month'),t('下月','Next month')]);
        settings.append(dates);make=()=>({type:key,timePeriod:dates.value});
      }else if(key==='uniqueValues'||key==='duplicateValues'){
        const dropdown=select(t('值类型','Value type'),['duplicateValues','uniqueValues'],[t('重复','Duplicate'),t('唯一','Unique')]);
        dropdown.value=key;settings.append(dropdown);make=()=>({type:dropdown.value});
      }else if(key==='above'||key==='below'){
        settings.append(element('span','',titles[key]));make=()=>({type:'aboveAverage',aboveAverage:key==='above'});
      }else if(ranking.includes(key)){
        const percent=key.endsWith('Pct'),rank=input(t('数量','Rank'),'10','number');
        rank.min='1';rank.max=percent?'100':'1000';rank.required=true;settings.append(rank,element('span','',percent?'%':t('项','items')));
        make=()=>({type:'top10',bottom:key.startsWith('bottom'),percent,rank:rank.valueAsNumber});
      }else{
        const preview=element('div','sheet-rule-preview');
        let visual:()=>Fields;
        if(key==='dataBar'){
          const bar=input(t('数据条颜色','Data bar color'),'#5278c4','color');
          const mode=select(t('填充方式','Bar fill'),['gradient','solid'],[t('渐变填充','Gradient fill'),t('实心填充','Solid fill')]);
          settings.append(mode,bar);visual=()=>makeBar(bar.value,mode.value==='gradient');
        }else if(key==='iconSet'){
          const name=select(t('图标样式','Icon style'),iconGroups.flat());
          settings.append(name);visual=()=>makeIcons(name.value);
        }else{
          const min=input(t('最小值颜色','Minimum color'),'#ff8041','color'),max=input(t('最大值颜色','Maximum color'),'#ffeb9c','color');
          settings.append(field(min.ariaLabel??'',min),field(max.ariaLabel??'',max));
          visual=()=>makeScale([min.value,max.value]);
        }
        const render=()=>preview.replaceChildren(conditionalSample(visual()));
        settings.oninput=render;render();settings.append(preview);
        make=()=>({type:key,visual:visual()});
      }
    }
    kind.onchange=refresh;
    if(advanced)form.append(field(kind.ariaLabel??'',kind));
    form.append(settings,style,error,footer);panel.append(element('strong','',caption),form);
    form.onsubmit=event=>{
      event.preventDefault();if(ok.disabled)return;
      ok.disabled=cancel.disabled=true;
      tools.app.act(async()=>{
        try{
          const rule=make();
          await submit(target,{...rule,...(!style.hidden&&{format:format()})});
          panel.close();
        }catch(e){
          error.textContent=e instanceof Error?e.message:String(e);ok.disabled=cancel.disabled=false;
        }
      });
    };
    refresh();document.body.append(panel);panel.showModal();
    const first=settings.querySelector('input');
    if(first&&first.type==='text'){first.focus();first.select()}
  };
  const actions=(keys:string[])=>[...keys.map(key=>({label:titles[key]??key,run:()=>edit(key)})),
    {label:t('其他规则…','More rules…'),separated:true,run:()=>edit(itemAt(keys, 0),true)}];
  return [
    {label:t('突出显示单元格规则','Highlight cells rules'),run:()=>{},children:actions(highlight)},
    {label:t('项目选取规则','Top/bottom rules'),run:()=>{},children:actions(ranking)},
    ...visualTypes.map((type:VisualKind)=>({label:titles[type]??type,run:()=>{
      const target=selected();if(target)conditionalGallery(tools,anchor,type,titles[type]??type,
        visual=>submit(target,{type,visual}),()=>edit(type,true));
    }})),
    {label:t('新建规则','New rule'),run:()=>edit('colorScale',true)},
    {label:t('清除规则','Clear rules'),run:()=>{},children:[
      {label:t('清除所选单元格的规则','Clear rules from selected cells'),run:()=>remove('conditions')},
      {label:t('清除整个工作表的规则','Clear rules from entire sheet'),run:()=>remove('sheetConditions')},
      {label:t('清除此表格的规则','Clear rules from this table'),disabled:!table,run:()=>{if(table)remove('conditions',table)}},
    ]},
    {label:t('管理规则','Manage rules'),run:manage},
  ];
}
