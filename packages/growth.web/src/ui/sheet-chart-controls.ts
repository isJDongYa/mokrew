import {object,records,stringValue,type Fields,type OfficeTools,type OfficeOption} from './office-ribbon.js';
import {type MenuAction} from './dom.js';

export function chartControls(tools:OfficeTools,sheetId:string,drawing:Fields,grid:()=>HTMLElement|undefined,
  open:(anchor:HTMLElement,mode:'layout'|'format'|'data'|'styles')=>void){
  const chart=object(drawing.chart),plots=records(chart.plots),axes=records(chart.axes);
  const series=plots.flatMap(p=>records(p.series)),line=plots.find(p=>p.type==='line');
  const active=series.find(s=>s.index===drawing.seriesIndex)??series[0];
  const kind=stringValue(drawing.partKind)||'chart';
  const label=(zh:string,en:string)=>tools.label([zh,en]);
  const edit=(kind:string,fields:Fields)=>({kind:'sheet.'+kind,sheetId,drawingId:drawing.id,...fields});
  const elementEdit=(fields:Fields)=>edit('setChartElements',fields);
  const toggle=(zh:string,en:string,key:string,value:unknown,disabled=false):MenuAction=>({
    ...tools.item([zh,en],disabled?undefined:elementEdit({[key]:!value})),checked:!!value,
  });
  const menu=(zh:string,en:string,children:MenuAction[],disabled=false):MenuAction=>({label:label(zh,en),children,disabled,run:()=>{}});
  const horizontal=axes.find(a=>a.position==='bottom'||a.position==='top');
  const vertical=axes.find(a=>a.position==='left'||a.position==='right');
  let control:HTMLButtonElement;
  const title=(zh:string,en:string,key:string,value:unknown):MenuAction=>({label:label(zh,en),run:()=>{
    tools.app.form(control,[{id:'caption',label:label(zh,en),value:stringValue(value)}],async v=>
      tools.dispatch(key==='title'?edit('setChartTitle',{title:v.caption}):elementEdit({[key]:v.caption})));
  }});
  const settings={label:label('其他设置…','More settings…'),run:()=>open(control,'layout')};
  const multi=records(line?.series).length>1;
  const canFit=plots.some(p=>['bar','line','area','scatter'].includes(String(p.type))&&p.direction!=='bar');
  const lines=[toggle('垂直线','Drop lines','dropLines',line?.dropLines),
    toggle('高低点连线','High-low lines','hiLowLines',line?.hiLowLines,!multi),
    toggle('涨跌柱线','Up/down bars','upDownBars',line?.upDownBars,!multi),
    tools.item(['取消线条与涨跌柱线','Remove lines and up/down bars'],elementEdit({dropLines:false,hiLowLines:false,upDownBars:false})),settings];
  control=tools.menu(['添加图表元素','Add chart element'],'list-plus',[
    menu('坐标轴','Axes',[toggle('主要横坐标轴','Primary horizontal','horizontal',!horizontal?.hidden),
      toggle('主要纵坐标轴','Primary vertical','vertical',!vertical?.hidden)],!axes.length),
    menu('轴标题','Axis titles',[title('横轴标题','Horizontal axis title','horizontalTitle',horizontal?.title),
      title('纵轴标题','Vertical axis title','verticalTitle',vertical?.title)],!axes.length),
    title('图表标题','Chart title','title',chart.title),
    menu('数据标签','Data labels',([['无','None',false,false],['数值','Values',true,false],['类别名称','Category names',false,true]] as const)
      .map(([zh,en,showValue,showCategory])=>tools.item([zh,en],{kind:'document.batch',commands:series.map(s=>
        edit('setChartDataLabels',{seriesIndex:s.index,showValue,showCategory,position:'ctr'}))})),!series.length||plots.some(p=>['of-pie','doughnut'].includes(String(p.type))||p.pieVariant==='3d')),
    toggle('数据表','Data table','dataTable',chart.dataTable,!canFit||plots.some(p=>p.type==='scatter')),
    menu('误差线','Error bars',[
      {label:label('固定值…','Fixed amount…'),run:()=>tools.app.form(control,[{id:'amount',type:'number',step:'any',value:'1',label:label('误差值','Amount')}],
        async v=>tools.dispatch(edit('setChartErrorBars',{seriesIndex:active?.index,amount:Number(v.amount),endCaps:true})))},
      tools.item(['删除误差线','Remove error bars'],elementEdit({seriesIndex:active?.index,remove:'errBars'}))],!canFit),
    menu('网格线','Gridlines',[toggle('主要水平网格线','Horizontal gridlines','verticalGrid',vertical?.majorGridlines),
      toggle('主要垂直网格线','Vertical gridlines','horizontalGrid',horizontal?.majorGridlines)],!axes.length),
    menu('图例','Legend',([['none','无','None'],['t','顶部','Top'],['b','底部','Bottom'],['l','左侧','Left'],['r','右侧','Right']] as const)
      .map(([position,zh,en])=>tools.item([zh,en],edit('setChartLegend',{position})))),
    menu('趋势线','Trendline',[tools.item(['线性','Linear'],edit('setChartTrendline',{seriesIndex:active?.index,displayEquation:false})),
      tools.item(['删除趋势线','Remove trendline'],elementEdit({seriesIndex:active?.index,remove:'trendline'}))],!canFit),
    menu('线条和涨跌柱线','Lines and up/down bars',lines,!line),settings,
  ],false,'position');
  const choices:OfficeOption[]=[['chart',['图表区','Chart area']],['plot',['绘图区','Plot area']]];
  if(chart.title)choices.push(['title',['图表标题','Chart title']]);
  if(chart.legend)choices.push(['legend',['图例','Legend']]);
  for(const s of series){
    const name=String(s.name||s.index);
    choices.push(['series:'+s.index,['系列 '+name,'Series '+name]]);
    const count=Math.min(1000,Array.isArray(s.values)?s.values.length:Array.isArray(s.yValues)?s.yValues.length:0);
    for(let n=0;n<count;n++)choices.push(['point:'+s.index+':'+n,[name+' · 数据点 '+(n+1),name+' · Point '+(n+1)]]);
  }
  const selected=kind==='point'?'point:'+drawing.seriesIndex+':'+drawing.visiblePoint:kind==='series'?'series:'+drawing.seriesIndex:kind;
  const selector=tools.select(['当前图表元素','Current chart element'],selected,choices,value=>{
    const node=grid()?.querySelector<HTMLElement>('[data-drawing-id="'+CSS.escape(String(drawing.id))+'"]');
    node?.dispatchEvent(new CustomEvent('worksheet-chart-target',{detail:value}));
  });
  const reset=tools.command(['重置所选元素样式','Reset selected element'],'rotate-ccw',kind==='axis'?undefined:
    edit('setChartAppearance',{reset:true,...(kind==='series'||kind==='point'?{seriesIndex:active?.index,pointIndex:drawing.pointIndex}:{element:kind})}));
  const format=tools.action(['设置所选内容格式','Format selection'],'palette',a=>open(a,'format'),{disabled:kind==='axis'});
  format.setAttribute('data-format-chart','');
  const current=tools.group(['当前所选内容','Current selection'],tools.rows([selector],[reset,format]));
  return {current,control};
}
