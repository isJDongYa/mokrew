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
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import { numeric, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { type Caption } from '@mokrew/workbench/ui/values';
import type { ChartElement } from '@mokrew/document/drawing/slide-chart-scene';

export function chartElementOptions(chart:Fields, target:ChartElement|undefined, label:(name:Caption)=>string,
  apply:(kind:string,fields:Fields)=>void) {
  const appearance=object(chart.chartAppearance);
  const line=appearance.plot==='line';
  const series=records(chart.series);
  const axisTargets=object(appearance.axisTitleTargets);
  const panel=element('section');
  const entries=element('div');
  const options=element('div');
  Object.assign(entries.style,{display:'grid',gridTemplateColumns:'repeat(3,1fr)',gap:'3px'});
  Object.assign(options.style,{display:'grid',gap:'4px',paddingTop:'6px'});
  panel.append(entries,options);
  const commit=(setting:Fields)=>apply('setChartLayout',{mode:'element',setting});
  const choices=(name:Caption,values:[string,Caption][],value:string)=>{
    const selector=element('select');
    selector.setAttribute('aria-label',label(name));
    for (const [key,caption] of values) selector.append(new Option(label(caption),key));
    selector.value=value;
    options.append(field(label(name),selector));
    return selector;
  };
  const text=(caption:Caption,value:string,type='text')=>{
    const box=input(label(caption),value,type);
    box.setAttribute('aria-label',label(caption));
    options.append(field(label(caption),box));
    return box;
  };
  const number=(caption:Caption,value:number,min:number,max:number)=>{
    const box=text(caption,String(value),'number');
    box.min=String(min); box.max=String(max);
    return box;
  };
  const check=(caption:Caption,active:boolean)=>{
    const box=element('input');
    box.type='checkbox';
    box.checked=active;
    box.setAttribute('aria-label',label(caption));
    const entry=element('label');
    entry.append(box,element('span','',label(caption)));
    options.append(entry);
    return box;
  };
  const action=(key:string,caption:Caption,run:()=>void,pressed?:boolean,disabled=false)=>{
    const option=button(label(caption),run);
    option.dataset.chartChoice=key;
    option.disabled=disabled;
    if (pressed!==undefined) option.setAttribute('aria-pressed',String(pressed));
    options.append(option);
    return option;
  };
  const more=(render:()=>void)=>action('more',['更多选项','More options'],()=>{
    options.replaceChildren();
    render();
    options.querySelector<HTMLElement>('input,select,button')?.focus({preventScroll:true});
  });
  const submit=(run:()=>void)=>action('apply',['应用设置','Apply options'],run);
  const group=(key:string,caption:Caption,render:()=>void,disabled=false)=>{
    const header=button(label(caption),()=>{
      const close=options.dataset.chartOptions===key;
      options.replaceChildren();
      for (const entry of entries.children) entry.setAttribute('aria-expanded',String(entry===header && !close));
      if (close) { delete options.dataset.chartOptions; return }
      options.dataset.chartOptions=key;
      options.setAttribute('aria-label',label(caption));
      render();
    });
    header.dataset.chartGroup=key;
    header.setAttribute('aria-expanded','false');
    header.disabled=disabled;
    entries.append(header);
  };
  const titles=object(appearance.axisTitles);
  const selectedAxis=target?.axis==='value'?'value':'category';
  const axisChoices:[string,Caption][]=[['category',['主要横向坐标轴','Primary horizontal']],['value',['主要纵向坐标轴','Primary vertical']]];
  const visible=(axis:string)=>!(axis==='category'?appearance.hideCategory:appearance.hideValue);
  const placeholder=label(['坐标轴标题','Axis title']);
  group('axis',['坐标轴','Axes'],()=>{
    for (const [axis,caption] of axisChoices) action(axis,caption,()=>commit({element:'axis',axis,visible:!visible(axis)}),visible(axis),!axisTargets[axis]);
    more(()=>{
      const axis=choices(['坐标轴','Axis'],axisChoices,selectedAxis);
      const show=check(['显示轴线、刻度与标签','Show axis, ticks and labels'],visible(axis.value));
      axis.onchange=()=>{show.checked=visible(axis.value)};
      submit(()=>commit({element:'axis',axis:axis.value,visible:show.checked}));
    });
  });
  group('axisTitles',['轴标题','Axis titles'],()=>{
    for (const [axis,caption] of axisChoices) action(axis,caption,()=>apply('setChartAxisTitle',{axis,text:titles[axis]?'':placeholder}),
      Boolean(titles[axis]),!axisTargets[axis] || object(axisTargets[axis]).textEditable===false);
    more(()=>{
      const axis=choices(['坐标轴','Axis'],axisChoices,selectedAxis);
      const box=text(['标题文字','Title text'],stringValue(titles[axis.value]));
      axis.onchange=()=>{box.value=stringValue(titles[axis.value])};
      submit(()=>apply('setChartAxisTitle',{axis:axis.value,text:box.value}));
    });
  });
  const none:Caption=['无','None'];
  group('title',['图表标题','Chart title'],()=>{
    const title=stringValue(chart.title) || label(['图表标题','Chart title']);
    const write=(text:string,overlay:boolean)=>apply('setChartTitle',{text,overlay});
    action('none',none,()=>write('',false),!appearance.titlePresent);
    action('top',['图表上方','Above chart'],()=>write(title,false),!!appearance.titlePresent && !appearance.titleOverlay);
    action('overlay',['居中覆盖','Centered overlay'],()=>write(title,true),!!appearance.titleOverlay);
    more(()=>{
      const box=text(['标题文字','Title text'],title);
      const overlap=check(['覆盖绘图区','Overlay plot'],!!appearance.titleOverlay);
      submit(()=>write(box.value,overlap.checked));
    });
  },appearance.titleEditable===false);
  const labelPositions:[string,Caption][]=[['ctr',['居中','Center']]];
  if (line) labelPositions.push(['l',['左侧','Left']],['r',['右侧','Right']],['t',['上方','Above']],['b',['下方','Below']]);
  else labelPositions.push(['outEnd',['外侧末端','Outside end']],['inEnd',['内侧末端','Inside end']],['inBase',['内侧基部','Inside base']]);
  group('labels',['数据标签','Data labels'],()=>{
    const data=object(appearance.labels);
    const position=stringValue(data.position)||(line?'t':'outEnd');
    const write=(position:string,showValue:boolean,showSeries=false,showCategory=false,separator=', ')=>
      apply('setChartDataLabels',{position,showValue,showSeries,showCategory,separator});
    action('none',none,()=>write(position,false),!(data.showValue||data.showSeries||data.showCategory));
    for (const [key,caption] of labelPositions) action(key,caption,()=>write(key,true),!!data.showValue && data.position===key);
    more(()=>{
      const place=choices(['标签位置','Label position'],labelPositions,position);
      const value=check(['值','Value'],data.showValue!==false);
      const name=check(['系列名称','Series name'],!!data.showSeries);
      const category=check(['类别名称','Category name'],!!data.showCategory);
      const sep=text(['分隔符','Separator'],stringValue(data.separator)||', ');
      submit(()=>write(place.value,value.checked,name.checked,category.checked,sep.value));
    });
  });
  group('table',['数据表','Data table'],()=>{
    const data=object(appearance.dataTable ?? appearance.hiddenDataTable);
    action('none',none,()=>apply('setChartDataTable',{visible:false}),!appearance.dataTable);
    action('keys',['显示图例项标示','With legend keys'],()=>apply('setChartDataTable',{visible:true,keys:true}),!!appearance.dataTable && !!data.keys);
    action('plain',['无图例项标示','No legend keys'],()=>apply('setChartDataTable',{visible:true,keys:false}),!!appearance.dataTable && !data.keys);
    more(()=>{
      const flags:[string,Caption][]=[['horizontal',['水平边框','Horizontal borders']],['vertical',['垂直边框','Vertical borders']],
        ['outline',['轮廓线','Outline']],['keys',['图例标示','Legend keys']]];
      const boxes=flags.map(([name,caption])=>[name,check(caption,data[name]!==false)] as const);
      submit(()=>apply('setChartDataTable',{visible:true,...Object.fromEntries(boxes.map(([name,box])=>[name,box.checked]))}));
    });
  });
  const seriesChoices=series.map((item):[string,Caption]=>{
    const name=stringValue(item.name)||String(numeric(item.index)+1);
    return [String(item.index),[name,name]];
  });
  const seriesSelector=()=>choices(['目标系列','Target series'],seriesChoices,String(target?.seriesIndex??series[0]?.index));
  const selectedStyle=(index:number)=>records(appearance.series).find(item=>item.index===index);
  group('errors',['误差线','Error bars'],()=>{
    const scope=seriesSelector();
    const write=(type:string,value=1,direction='both')=>commit({element:'errors',seriesIndex:Number(scope.value),errors:type?{type,value,direction}:null});
    const types:[string,Caption][]=[['stdErr',['标准误差','Standard error']],['percentage',['百分比','Percentage']],['stdDev',['标准偏差','Standard deviation']]];
    action('none',none,()=>write(''));
    for (const [key,name] of types) action(key,name,()=>write(key,key==='percentage'?5:1));
    more(()=>{
      const actual=object(selectedStyle(Number(scope.value))?.errors);
      options.append(field(label(['目标系列','Target series']),scope));
      const type=choices(['误差量','Error amount'],[...types,['fixedVal',['固定值','Fixed value']]],stringValue(actual.type)||'fixedVal');
      const direction=choices(['方向','Direction'],[['both',['双向','Both']],['plus',['正偏差','Plus']],['minus',['负偏差','Minus']]],stringValue(actual.direction)||'both');
      const value=number(['值','Value'],numeric(actual.value)||1,.001,1e6);
      value.disabled=type.value==='stdErr';
      type.onchange=()=>{value.disabled=type.value==='stdErr'};
      submit(()=>write(type.value,type.value==='stdErr'?1:Number(value.value),direction.value));
    });
  },!series.length);
  group('grid',['网格线','Gridlines'],()=>{
    const choicesList:[string,Caption][]=[['majorHorizontal',['主轴主要水平网格线','Primary major horizontal']],
      ['majorVertical',['主轴主要竖直网格线','Primary major vertical']],['minorHorizontal',['主轴次要水平网格线','Primary minor horizontal']],
      ['minorVertical',['主轴次要竖直网格线','Primary minor vertical']]];
    const enabled=(key:string)=>key==='minorHorizontal'?!!appearance.minorGridlines&&!object(appearance.minorGridlines).hidden:!!appearance[key];
    const write=(grid:string,visible:boolean)=>grid==='minorHorizontal'?apply('setChartMinorGridlines',{visible}):commit({element:'grid',grid,visible});
    for (const [key,name] of choicesList) action(key,name,()=>write(key,!enabled(key)),enabled(key));
    more(()=>{
      const grid=choices(['网格线','Gridlines'],choicesList,'majorHorizontal');
      const show=check(['显示网格线','Show gridlines'],enabled(grid.value));
      grid.onchange=()=>{show.checked=enabled(grid.value)};
      submit(()=>write(grid.value,show.checked));
    });
  });
  group('legend',['图例','Legend'],()=>{
    const current=stringValue(object(appearance.legend).position);
    const places:[string,Caption][]=[['r',['右侧','Right']],['t',['顶部','Top']],['l',['左侧','Left']],['b',['底部','Bottom']]];
    action('none',none,()=>apply('setChartLegend',{position:null}),!current);
    for (const [position,caption] of places) action(position,caption,()=>apply('setChartLegend',{position}),current===position);
    more(()=>{
      const p=choices(['图例位置','Legend position'],[...places,['tr',['右上方','Top right']]],current||'r');
      submit(()=>apply('setChartLegend',{position:p.value}));
    });
  });
  group('lines',['线条','Lines'],()=>{
    action('none',none,()=>commit({element:'lines',lines:null}),!appearance.dropLines && !appearance.hiLowLines);
    action('dropLines',['垂直线','Drop lines'],()=>commit({element:'lines',lines:'dropLines'}),!!appearance.dropLines);
    action('hiLowLines',['高低点连线','High-low lines'],()=>commit({element:'lines',lines:'hiLowLines'}),!!appearance.hiLowLines,series.length<2);
  },!line);
  group('trend',['趋势线','Trendline'],()=>{
    const scope=seriesSelector();
    const write=(type:string,forward=0,period=2,equation=true)=>commit({element:'trend',seriesIndex:Number(scope.value),
      trend:type?{type,forward:type==='movingAvg'?0:forward,period:type==='movingAvg'?period:2,equation:type!=='movingAvg' && equation}:null});
    action('none',none,()=>write(''));
    action('linear',['线性','Linear'],()=>write('linear'));
    action('exp',['指数','Exponential'],()=>write('exp'));
    action('forecast',['线性预测','Linear forecast'],()=>write('linear',2));
    action('movingAvg',['移动平均','Moving average'],()=>write('movingAvg'));
    more(()=>{
      const actual=object(selectedStyle(Number(scope.value))?.trend);
      options.append(field(label(['目标系列','Target series']),scope));
      const type=choices(['类型','Type'],[['linear',['线性','Linear']],['exp',['指数','Exponential']],['movingAvg',['移动平均','Moving average']]],
        stringValue(actual.type)||'linear');
      const forward=number(['向前预测期数','Forward forecast'],numeric(actual.forward),0,100);
      const period=number(['移动平均周期','Moving average period'],numeric(actual.period)||2,2,255);
      const equation=check(['显示公式','Display equation'],actual.equation!==false);
      const update=()=>{forward.disabled=equation.disabled=type.value==='movingAvg';period.disabled=!forward.disabled};
      update(); type.onchange=update;
      submit(()=>write(type.value,Number(forward.value),Number(period.value),equation.checked));
    });
  },!series.length);
  group('bars',['涨/跌柱线','Up/down bars'],()=>{
    action('none',none,()=>commit({element:'bars',gap:null}),appearance.barGap===undefined);
    action('show',['涨/跌柱线','Up/down bars'],()=>commit({element:'bars',gap:150}),appearance.barGap!==undefined);
    more(()=>{
      const gap=number(['间隙宽度（%）','Gap width (%)'],typeof appearance.barGap==='number'?appearance.barGap:150,0,500);
      submit(()=>commit({element:'bars',gap:Number(gap.value)}));
    });
  },!line||series.length<2);
  return panel;
}
