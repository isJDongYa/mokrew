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
import type { SelectedDrawing, SpreadsheetEdit, SourceCommand, SheetTools } from './sheet-workbench.js';
import { optionalField, itemAt, isList, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { OfficeOption } from '@mokrew/document/ui/office-ribbon';
import { type MenuAction } from '@mokrew/workbench/ui/elements';

export function chartControls(tools:SheetTools,sheetId:string,drawing:SelectedDrawing,grid:()=>HTMLElement|undefined,
  open:(anchor:HTMLElement,mode:'layout'|'format'|'data'|'styles')=>void,locked=false){
  const chart=object(drawing.chart),plots=records(chart.plots),axes=records(chart.axes);
  const series=plots.flatMap(p=>records(p.series)),line=plots.find(p=>p.type==='line');
  const active=series.find(s=>s.index===drawing.seriesIndex)??series[0];
  const kind=stringValue(drawing.partKind)||'chart';
  const label=(zh:string,en:string)=>tools.label([zh,en]);
  const edit=<K extends string, const Payload extends object>(kind:K,fields:Payload)=>({kind:`sheet.${kind}` as const,sheetId,drawingId:drawing.id,...fields});
  const elementEdit=(fields:Omit<SourceCommand<'sheet.setChartElements'>,'kind'|'sheetId'|'drawingId'>)=>edit('setChartElements',fields);
  const toggle=(zh:string,en:string,key:string,value:unknown,disabled=false):MenuAction=>({
    ...tools.item([zh,en],disabled?undefined:elementEdit({[key]:!value})),checked:!!value,
  });
  const menu=(zh:string,en:string,children:MenuAction[],disabled=false):MenuAction=>({label:label(zh,en),children,disabled,hoverOpen:true,run:()=>{}});
  const more=(run:()=>void):MenuAction=>({label:label('更多选项…','More options…'),run});
  const horizontal=axes.find(a=>a.position==='bottom'||a.position==='top');
  const vertical=axes.find(a=>a.position==='left'||a.position==='right');
  let control:HTMLButtonElement;
  type Input=Parameters<typeof tools.app.form>[1][number];
  const form=(fields:Input[],change:(v:Record<string,string>)=>SpreadsheetEdit,anchor:HTMLElement=control)=>
    tools.app.form(anchor.getBoundingClientRect(),fields,v=>tools.dispatch(change(v)));
  const input=(id:string,zh:string,en:string,v:unknown,type='text'):Input=>({id,label:label(zh,en),value:stringValue(v),type});
  const choices=(id:string,zh:string,en:string,v:string,options:[string,string,string][]):Input=>({
    ...input(id,zh,en,v),options:options.map(([value,zh,en])=>({value,label:label(zh,en)})),
  });
  const flag=(id:string,zh:string,en:string,v:boolean)=>choices(id,zh,en,v?'1':'0',[['1','显示','Show'],['0','隐藏','Hide']]);
  const titles=[input('horizontalTitle','横轴标题','Horizontal axis title',horizontal?.title),
    input('verticalTitle','纵轴标题','Vertical axis title',vertical?.title)];
  const axesNames=[['主要横坐标轴','Primary horizontal'],['主要纵坐标轴','Primary vertical']] as const;
  const grids=[['vertical','主轴主要水平网格线','Primary major horizontal',vertical?.majorGridlines],
    ['horizontal','主轴主要垂直网格线','Primary major vertical',horizontal?.majorGridlines],
    ['verticalMinor','主轴次要水平网格线','Primary minor horizontal',vertical?.minorGridlines],
    ['horizontalMinor','主轴次要垂直网格线','Primary minor vertical',horizontal?.minorGridlines]] as const;
  const side=axes.find(axis=>axis.position==='right');
  const across=side&&axes.find(axis=>axis.id===side.crossesAxisId);
  if(side&&across)titles.push(input('secondaryHorizontalTitle','次横轴标题','Secondary horizontal axis title',across.title),
    input('secondaryVerticalTitle','次纵轴标题','Secondary vertical axis title',side.title));
  const multi=records(line?.series).length>1;
  const canFit=plots.some(p=>['bar','line','area','scatter'].includes(String(p.type))&&p.direction!=='bar');
  const dataTable:[string,string,string][]=[['none','无','None'],['keys','显示图例项标示','With legend keys'],['plain','无图例项标示','Without legend keys']];
  const table=(id:string)=>elementEdit({dataTable:id!=='none',dataTableKeys:id==='keys'});
  const error=(errorType:string,amount=1)=>edit('setChartErrorBars',{seriesIndex:Number(active?.index),errorType,amount,endCaps:true});
  const fit=(trendType:string,settings:Fields={})=>edit('setChartTrendline',{seriesIndex:Number(active?.index),trendType,...settings,displayEquation:false});
  const caption=stringValue(chart.title);
  const title=(overlay:boolean):SpreadsheetEdit=>{
    const place=elementEdit({titleOverlay:overlay});
    return caption?place:{kind:'document.batch',commands:[edit('setChartTitle',{title:label('图表标题','Chart title')}),place]};
  };
  const legend=(position:string)=>edit('setChartLegend',{position});
  const labels=(position:string,category=false):SpreadsheetEdit=>({kind:'document.batch',commands:
    (['series','point'].includes(kind)&&active?[active]:series).map(s=>edit('setChartDataLabels',{
      ...(kind==='point'?{pointIndex:Number(drawing.pointIndex)}:{}),seriesIndex:Number(s.index),showValue:position!=='none',showCategory:category,position:position==='none'?'ctr':position,
    }))});
  const positions:[string,string,string][]=[['none','无','None'],['ctr','居中','Center'],['l','左侧','Left'],['r','右侧','Right'],['t','上方','Above'],['b','下方','Below']];
  control=tools.menu(['添加图表元素','Add chart element'],'list-plus',[
    menu('坐标轴','Axes',[toggle('主要横坐标轴','Primary horizontal','horizontal',!horizontal?.hidden),
      toggle('主要纵坐标轴','Primary vertical','vertical',!vertical?.hidden),
      ...(side&&across?[toggle('次要横坐标轴','Secondary horizontal','secondaryHorizontal',!across.hidden),
        toggle('次要纵坐标轴','Secondary vertical','secondaryVertical',!side.hidden)]:[]),more(()=>form([
        flag('h','主要横坐标轴','Primary horizontal',!horizontal?.hidden),flag('v','主要纵坐标轴','Primary vertical',!vertical?.hidden),
      ],v=>elementEdit({horizontal:v.h==='1',vertical:v.v==='1'})))],!axes.length),
    menu('轴标题','Axis titles',[...axesNames.map(([zh,en],i)=>({label:label(zh,en),
      run:()=>form([itemAt(titles, i)],elementEdit)})),
      ...titles.slice(2).map(item=>({label:item.label,run:()=>form([item],elementEdit)})),more(()=>form(titles,elementEdit))],!axes.length),
    menu('图表标题','Chart title',[
      tools.item(['无','None'],edit('setChartTitle',{title:''})),
      tools.item(['图表上方','Above chart'],title(false)),tools.item(['居中覆盖','Centered overlay'],title(true)),
      more(()=>form([input('title','图表标题','Chart title',caption)],v=>edit('setChartTitle',{title:v.title??''})))]),
    menu('数据标签','Data labels',[...positions.map(([p,zh,en])=>tools.item([zh,en],labels(p))),
      more(()=>form([choices('position','标签位置','Label position','ctr',positions),flag('category','类别名称','Category names',false)],
        v=>labels(v.position??'',v.category==='1'&&v.position!=='none')))],
      !series.length||plots.some(p=>['of-pie','doughnut'].includes(String(p.type))||p.pieVariant==='3d')),
    menu('数据表','Data table',[...dataTable.map(([p,zh,en])=>tools.item([zh,en],table(p))),
      more(()=>form([choices('table','数据表','Data table',chart.dataTable?chart.dataTableKeys?'keys':'plain':'none',dataTable)],v=>table(v.table??'')))],
      !canFit||plots.some(p=>p.type==='scatter')),
    menu('误差线','Error bars',[
      tools.item(['无','None'],elementEdit({seriesIndex:Number(active?.index),remove:'errBars'})),
      tools.item(['标准误差','Standard error'],error('stdErr')),tools.item(['百分比','Percentage'],error('percentage',5)),
      tools.item(['标准偏差','Standard deviation'],error('stdDev')),more(()=>form([
        choices('type','误差量','Error amount','fixedVal',[['fixedVal','固定值','Fixed value'],['percentage','百分比','Percentage'],['stdDev','标准偏差','Standard deviation']]),
        {...input('amount','误差值','Amount',1,'number'),step:'any'}],v=>error(v.type??'',Number(v.amount))))],!canFit),
    menu('网格线','Gridlines',[...grids.map(([key,zh,en,val])=>toggle(zh,en,key+'Grid',val)),
      more(()=>form(grids.map(([key,zh,en,val])=>flag(key+'Grid',zh,en,!!val)),
        v=>elementEdit(Object.fromEntries(Object.entries(v).map(([key,val])=>[key,val==='1'])))))],!axes.length),
    menu('图例','Legend',[...([['none','无','None'],['r','右侧','Right'],['t','顶部','Top'],['l','左侧','Left'],['b','底部','Bottom']] as const)
      .map(([position,zh,en])=>tools.item([zh,en],legend(position))),more(()=>open(control,'layout'))]),
    menu('线条','Lines',[tools.item(['无','None'],elementEdit({dropLines:false,hiLowLines:false})),
      toggle('垂直线','Drop lines','dropLines',line?.dropLines),toggle('高低点连线','High-low lines','hiLowLines',line?.hiLowLines,!multi)],!line),
    menu('趋势线','Trendline',[
      tools.item(['无','None'],elementEdit({seriesIndex:Number(active?.index),remove:'trendline'})),
      tools.item(['线性','Linear'],fit('linear',{forward:0})),tools.item(['指数','Exponential'],fit('exp')),
      tools.item(['线性预测','Linear forecast'],fit('linear',{forward:2})),tools.item(['移动平均','Moving average'],fit('movingAvg',{period:2})),
      more(()=>form([choices('type','趋势线类型','Trendline type','movingAvg',[['linear','线性预测','Linear forecast'],['movingAvg','移动平均','Moving average']]),
        input('count','周期','Period',2,'number')],v=>fit(v.type??'',{[v.type==='linear'?'forward':'period']:Number(v.count)})))],!canFit),
    menu('涨跌柱线','Up/down bars',[tools.item(['无','None'],elementEdit({upDownBars:false})),
      tools.item(['涨跌柱线','Up/down bars'],elementEdit({upDownBars:true})),
      more(()=>form([input('gap','间隙宽度 (%)','Gap width (%)',line?.barGap??150,'number')],v=>elementEdit({upDownBars:true,barGap:Number(v.gap)})))],!multi),
  ],false,'position');
  control.disabled=locked;
  const parts:OfficeOption[]=[['chart',['图表区','Chart area']],['plot',['绘图区','Plot area']]];
  if(chart.title)parts.push(['title',['图表标题','Chart title']]);
  if(chart.legend)parts.push(['legend',['图例','Legend']]);
  for(const [axis,key] of [[horizontal,'category'],[vertical,'value']] as const){
    if(!axis)continue;
    const text=key==='category'?label('水平（类别）轴','Horizontal (category) axis'):label('垂直（值）轴','Vertical (value) axis');
    if(!axis.hidden)parts.push(['axis:'+key,[text,text]]);
    if(axis.majorGridlines)parts.push(['grid:'+key,[text+' 主要网格线',text+' major gridlines']]);
  }
  for(const s of series){
    const name=String(s.name||s.index);
    parts.push(['series:'+s.index,['系列 '+name,'Series '+name]]);
  }
  const axis=kind==='axis'||kind==='grid'?(drawing.axisKey==='category'?horizontal:drawing.axisKey==='secondary'?
    axes.find(a=>a.position==='right'):vertical):undefined;
  const selected=kind==='series'||kind==='point'?'series:'+drawing.seriesIndex:axis?kind+':'+drawing.axisKey:kind;
  const choose=(value:string)=>{
    const node=grid()?.querySelector<HTMLElement>('[data-drawing-id="'+CSS.escape(String(drawing.id))+'"]');
    node?.dispatchEvent(new CustomEvent('worksheet-chart-target',{detail:value}));
  };
  const selector=tools.select(['当前图表元素','Current chart element'],selected,parts,choose);
  const points:OfficeOption[]=[['',['选择数据点','Select a point']]];
  if(active&&['series','point'].includes(kind)){
    const count=Math.min(1000,isList(active.values)?active.values.length:isList(active.yValues)?active.yValues.length:0);
    for(let i=0;i<count;i++)points.push([String(i),['数据点 '+(i+1),'Point '+(i+1)]]);
  }
  const point=tools.select(['系列数据点','Series point'],kind==='point'?String(drawing.visiblePoint):'',points,
    value=>choose(value===''?'series:'+active?.index:'point:'+active?.index+':'+value));
  const stroke=(axisLine:string|null)=>elementEdit({...optionalField('axisId',typeof axis?.id==='string'?axis.id:undefined),grid:kind==='grid',axisLine});
  const reset=tools.command(['重置所选元素样式','Reset selected element'],'rotate-ccw',locked?undefined:axis?stroke(null):
    kind==='chart'?{kind:'document.batch',commands:[
      ...['chart','plot',...(chart.title?['title']:[]),...(chart.legend?['legend']:[])].map(element=>edit('setChartAppearance',{element,reset:true})),
      ...series.map(s=>edit('setChartAppearance',{seriesIndex:Number(s.index),reset:true}))]}:
    edit('setChartAppearance',{reset:true,...(kind==='series'||kind==='point'?{seriesIndex:Number(active?.index),pointIndex:Number(drawing.pointIndex)}:{element:kind})}));
  const format=tools.action(['设置所选内容格式','Format selection'],'palette',a=>{
    if(!axis){open(a,'format');return}
    form([input('stroke','线条颜色','Line color',axis[kind==='grid'?'gridColor':'lineColor']??'#64748b','color')],v=>stroke(v.stroke??''),a);
  },{disabled:locked});
  format.setAttribute('data-format-chart','');
  const current=tools.group(['当前所选内容','Current selection'],tools.rows([selector,...(points.length>1?[point]:[])],[format,reset]));
  return {current,control};
}
