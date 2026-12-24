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
import type { SourceCommand, SheetTools } from './sheet-workbench.js';
type ChartCommand = SourceCommand<'sheet.setChartType'|'sheet.updateChartSeries'|'sheet.setChartSource'|'sheet.setChartSelection'|'sheet.setChartElements'|'sheet.setChartAppearance'|'sheet.setChartTitle'|'sheet.setChartLegend'|'sheet.setChartDataLabels'|'sheet.setChartSecondaryAxis'>;
export type ChartChange = { [K in ChartCommand['kind']]: Omit<Extract<ChartCommand,{kind:K}>,'sheetId'|'drawingId'> }[ChartCommand['kind']];
type ChartInsert = Omit<SourceCommand<'sheet.addChart'>,'kind'|'sheetId'>;
import { optionalField, itemAt, isList, numeric, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { isSheetList, isNumberList } from './sheet-inputs.js';

import { button, element, input, field } from '@mokrew/workbench/ui/elements';
import {sheetRange,sheetColumn,sheetAddress,sheetLimits} from '@mokrew/document/sheet-layout';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import type {RangePicker} from './sheet-page-setup.js';
import {gridPickButton} from './sheet-tool-controls.js';
import type { OfficeOption } from '@mokrew/document/ui/office-ribbon';
import {renderOfficeChart} from './sheet-chart-render.js';

export function sheetChartOptions(app:Workbench,anchor:HTMLElement,mode:'data'|'styles'|'layout'|'format',
  drawing:Fields,reference:string,rows:boolean,canReshape:boolean,pick:RangePicker,
  send:(changes:ChartChange[])=>Promise<unknown>){
  const zh=app.language.startsWith('zh');
  const label=(a:string,b:string)=>zh?a:b;
  const chart=object(drawing.chart);
  const plots=records(chart.plots);
  const series=plots.flatMap(plot=>records(plot.series));
  const first=itemAt(series, 0);
  const scope=series.find(s=>s.index===drawing.seriesIndex)??first;
  const panel=element('div','menu form-popover sheet-chart-options');
  panel.setAttribute('role','dialog');
  const title=mode==='data'?label('选择数据','Select data'):mode==='styles'?label('快速样式','Quick styles'):
    mode==='layout'?label('图表元素设置','Chart elements'):stringValue(drawing.partName)||label('设置系列格式','Format series');
  panel.setAttribute('aria-label',title);
  const controls=element('div','sheet-chart-fields');
  const sample=element('div','sheet-chart-sample');
  const dismiss=()=>mode==='format'?panel.remove():app.popups.close();
  const ok=button(label('确定','OK'),()=>{
    if(ok.disabled)return;
    app.act(async()=>{
      ok.disabled=true;
      try{if(changes.length)await send(changes);if(panel.isConnected)dismiss()}
      finally{ok.disabled=false}
    });
  },undefined,'primary-button');
  const cancel=button(label('取消','Cancel'),dismiss,undefined,'flat-button');
  const footer=element('div','actions');
  footer.append(cancel,ok);
  panel.append(element('strong','',title),controls,sample,footer);
  let changes:ChartChange[]=[];
  const mapSeries=(apply:(item:Fields,index:number)=>Fields)=>({...chart,plots:plots.map(plot=>({...plot,series:records(plot.series).map(apply)}))});
  const render=(current:Fields)=>sample.replaceChildren(renderOfficeChart(current));
  const previewOnHover=(control:HTMLButtonElement)=>{
    let original:Node|undefined;
    control.addEventListener('pointerenter',()=>{
      const graphic=control.querySelector('canvas');
      if(!graphic||original)return;
      original=sample.firstChild??undefined;
      const copy=element('canvas','office-chart');
      copy.width=graphic.width;copy.height=graphic.height;
      copy.getContext('2d')?.drawImage(graphic,0,0);
      sample.replaceChildren(copy);
    });
    control.addEventListener('pointerleave',()=>{
      if(original)sample.replaceChildren(original);
      original=undefined;
    });
    control.addEventListener('click',()=>{original=undefined});
  };
  const check=(name:string,checked:boolean,parent:HTMLElement=controls)=>{
    const item=input(name,'','checkbox');
    item.checked=checked;
    parent.append(field(name,item));
    return item;
  };
  render(chart);
  if(mode==='data'){
    const ref=input(label('图表数据区域','Chart data range'),reference);
    ref.setAttribute('aria-label',ref.placeholder);
    const source=element('div','actions');
    source.append(field(ref.placeholder,ref),gridPickButton(app,panel,ref,pick));
    controls.append(source);
    const header=check(label('所选区域包含首行标题','Selection includes headers'),false);
    const byRow=input('','','radio'),byCol=input('','','radio');
    byRow.name=byCol.name='series-direction';
    byRow.checked=rows;byCol.checked=!rows;
    byRow.setAttribute('aria-label',label('按行绘制系列','Series in rows'));
    byCol.setAttribute('aria-label',label('按列绘制系列','Series in columns'));
    const orientation=element('div','actions');
    orientation.append(element('span','',label('系列方向','Series direction')),
      field(label('行','Rows'),byRow),field(label('列','Columns'),byCol));
    controls.append(orientation);
    ref.disabled=header.disabled=byRow.disabled=byCol.disabled=!canReshape;
    const editSource=source.querySelector('button');
  if(editSource)editSource.disabled=!canReshape;
    const lists=element('div','sheet-chart-lists');
    const x=element('fieldset'),y=element('fieldset');
    x.append(element('legend','',label('图例项（系列）','Series')));
    y.append(element('legend','',label('分类轴标签','Categories')));
    lists.append(x,y);
    controls.append(lists);
    const order=series.map((_,i)=>i);
    const group=plots.flatMap((p,i)=>records(p.series).map(()=>i));
    const canSort=!chart.pivotSource&&!chart.explicitLegendEntries&&chart.format!=='extended';
    const entries=series.map((s,i)=>{
      const row=element('div','sheet-chart-series-choice');
      const name=stringValue(s.name)||String(i+1);
      const option=check(name,!s.hidden,row);
      const move=(step:number)=>{
        const from=order.indexOf(i),to=from+step;
        if(!canSort||to<0||to>=order.length||group[from]!==group[to])return;
        order.splice(from,1);
        order.splice(to,0,i);
        showOrder();
        refresh();
        row.scrollIntoView({block:'nearest'});
      };
      const up=button(label('上移系列 ','Move series up ')+name,()=>move(-1),'arrow-up');
      const down=button(label('下移系列 ','Move series down ')+name,()=>move(1),'arrow-down');
      if(canSort&&series.length>1)row.append(up,down);
      return {row,option,up,down};
    });
    const showOrder=()=>order.forEach((source,i)=>{
      const {row,up,down}=itemAt(entries, source);
      up.disabled=group[i]!==group[i-1];
      down.disabled=group[i]!==group[i+1];
      x.append(row);
    });
    showOrder();
    const seriesFields=entries.map(entry=>entry.option);
    const editBox=element('details','sheet-chart-series-editor');
    editBox.append(element('summary','',label('逐系列编辑','Edit series')));
    const inputs=series.map((s,i)=>{
      const box=element('div','sheet-chart-series-fields');
      const caption=label('系列 ','Series ')+(i+1);
      const name=input(caption+label(' 名称',' name'),stringValue(s.name));
      const x=input(caption+label(' 分类区域',' categories'),stringValue(s.categoryFormula??s.xFormula));
      const y=input(caption+label(' 数值区域',' values'),stringValue(s.valueFormula??s.yFormula));
      const hasRanges=Boolean(x.value&&y.value);
      x.disabled=y.disabled=!hasRanges;
      for(const c of [name,x,y]){
        c.setAttribute('aria-label',c.placeholder);
        box.append(field(c.placeholder,c));
      }
      editBox.append(box);
      return {name,x,y,hasRanges};
    });
    controls.append(editBox);
    const hidden=isNumberList(chart.hiddenCategories)?chart.hiddenCategories:[];
    const indices:number[]=isNumberList(first.availableIndices)?first.availableIndices:[];
    const categories=isSheetList(first.rawCategories)?first.rawCategories:[];
    const categoryFields=indices.map(i=>check(String(categories[i]??i+1),!hidden.includes(i),y));
    const refresh=()=>{
      const replace=reference!==ref.value||byRow.checked!==rows||header.checked;
      x.disabled=y.disabled=replace;
      editBox.hidden=replace;
      if(replace){
        const area=sheetRange(ref.value.trim().replace(/^=/u,''));
        ok.disabled=!area||area.start.column===area.end.column;
        changes=[{kind:'sheet.setChartSource',source:ref.value,rows:byRow.checked,includesHeader:header.checked}];
        sample.replaceChildren(element('span','',label('按新区域重新生成系列和分类，清除图表筛选。','Rebuild series and categories and clear chart filters.')));
        return;
      }
      const removed=series.filter((s,i)=>!seriesFields[i]?.checked).map(s=>Number(s.index));
      const mask=[...hidden.filter(n=>!indices.includes(n)),...indices.filter((n,i)=>!categoryFields[i]?.checked)];
      ok.disabled=removed.length===series.length||indices.length>0&&indices.every(n=>mask.includes(n));
      changes=[];
      for(const [i,{name,x,y,hasRanges}] of inputs.entries()){
        const original=itemAt(series, i);
        const delta:Fields={};
        if(name.value!==stringValue(original.name))delta.seriesName=name.value;
        if(hasRanges){
          if(!x.value.trim()||!y.value.trim())ok.disabled=true;
          if(x.value!==stringValue(original.categoryFormula??original.xFormula))delta.categoriesFormula=x.value.trim();
          if(y.value!==stringValue(original.valueFormula??original.yFormula))delta.valuesFormula=y.value.trim();
        }
        if(Object.keys(delta).length)changes.push({kind:'sheet.updateChartSeries',seriesIndex:Number(original.index),...delta});
      }
      const sorted=order.some((v,i)=>v!==i);
      if(sorted||series.some((s,i)=>!!s.hidden===seriesFields[i]?.checked)||mask.length!==hidden.length||mask.some(i=>!hidden.includes(i)))
        changes.push({kind:'sheet.setChartSelection',series:removed,categories:mask,
          ...(sorted?{seriesOrder:order.map(i=>Number(itemAt(series, i).index))}:{})});
      const preview=mapSeries(item=>{
        const at=indices.filter(i=>!mask.includes(i));
        const values=item.rawValues;
        return {...item,name:itemAt(inputs, series.indexOf(item)).name.value,hidden:removed.includes(Number(item.index)),sourceIndices:at,categories:at.map(i=>categories[i]),
          values:isSheetList(values)?at.map(i=>values[i]):item.values};
      });
      const flat=preview.plots.flatMap(p=>p.series);
      let at=0;
      render({...preview,plots:preview.plots.map(p=>({...p,series:p.series.map(()=>itemAt(flat, itemAt(order, at++)))}))});
    };
    controls.oninput=refresh;
    controls.onchange=refresh;
  }else if(mode==='styles'){
    const gallery=element('div','sheet-chart-layouts');
    controls.append(gallery);
    for(let i=1;i<=12;i++){
      const thumb=button(label('样式 ','Style ')+i,()=>{
        changes=[{kind:'sheet.setChartElements',builtInStyle:i},...series.map(s=>({kind:'sheet.setChartAppearance' as const,seriesIndex:Number(s.index),reset:true}))];
        render({...mapSeries(s=>({...s,fillColor:undefined,lineColor:undefined})),builtInStyle:i});
        for(const other of gallery.children)other.setAttribute('aria-pressed',String(other===thumb));
      },undefined,'flat-button');
      thumb.dataset.chartStyle=String(i);
      thumb.replaceChildren(renderOfficeChart({...mapSeries(s=>({...s,fillColor:undefined,lineColor:undefined})),builtInStyle:i}));
      previewOnHover(thumb);gallery.append(thumb);
    }
    const sets=[['#4279b5','#d27645','#408370','#8a63a1'],['#166748','#4da474','#9ed5a0','#e2b64e'],
      ['#374d79','#739ad0','#eb8776','#f1c976'],['#583874','#ab7ab0','#eba970','#77b3a8']];
    sets.forEach((colors,i)=>{
      const swatch=button(i===0?label('重置系列颜色','Reset series colors'):label('配色 ','Palette ')+i,()=>{
        const color=(item:Fields)=>itemAt(colors, series.indexOf(item)%colors.length);
        changes=series.map(item=>({kind:'sheet.setChartAppearance',seriesIndex:Number(item.index),...(i===0?{reset:true}:{color:color(item)})}));
        render(mapSeries(item=>({...item,fillColor:i===0?undefined:color(item)})));
      },undefined,'sheet-chart-swatch');
      swatch.replaceChildren(...colors.map(color=>{const bar=element('i');bar.style.background=color;return bar}));
      controls.append(swatch);
    });
  }else if(mode==='layout'){
    const heading=input(label('图表标题','Chart title'),stringValue(chart.title));
    const legend=element('select');
    for(const [v,name] of [['none',label('隐藏','Hide')],['b',label('底部','Bottom')],['r',label('右侧','Right')],
      ['t',label('上方','Top')],['l',label('左侧','Left')]] as const)legend.add(new Option(name,v));
    const oldPosition=chart.legend?stringValue(object(chart.legend).position)[0]||'b':'none';
    legend.value=oldPosition;
    const presets=element('div','sheet-chart-layouts');
    let elementChanges:Fields|undefined;
    controls.append(presets,field(heading.placeholder,heading),field(label('图例位置','Legend position'),legend));
    const labels=check(label('显示数值标签','Show values'),object(first.dataLabels).showValue===true);
    labels.disabled=!plots.every(p=>['bar','line','area'].includes(stringValue(p.type))&&p.direction!=='bar');
    let changeLabels=false;
    const refresh=()=>{
      changes=[];
      if(elementChanges)changes.push({kind:'sheet.setChartElements',...elementChanges});
      if(heading.value!==stringValue(chart.title))changes.push({kind:'sheet.setChartTitle',title:heading.value});
      if(legend.value!==oldPosition)changes.push({kind:'sheet.setChartLegend',position:legend.value});
      if(!labels.disabled&&changeLabels)changes.push(...series.map(s=>({kind:'sheet.setChartDataLabels' as const,seriesIndex:Number(s.index),position:'ctr',
        showValue:labels.checked,showCategory:object(s.dataLabels).showCategory===true})));
      const side=({b:'bottom',r:'right',t:'top',l:'left'})[legend.value];
      render({...mapSeries(s=>!changeLabels?s:{...s,dataLabels:{...object(s.dataLabels),showValue:labels.checked,position:'ctr'}}),
        ...previewLayout(elementChanges),title:heading.value,seriesLegend:!!side,legend:side?{position:side}:undefined});
    };
    function previewLayout(settings?:Fields){
      if(!settings)return {};
      return {dataTable:settings.dataTable,axes:records(chart.axes).map(a=>{
        const k=a.position==='bottom'||a.position==='top'?'horizontal':'vertical';
        return {...a,hidden:!settings[k],title:settings[k+'Title'],majorGridlines:settings[k+'Grid']};
      })};
    }
    const graphName=stringValue(chart.title)||stringValue(drawing.name);
    const layouts=[
      ['r',true,false,true,true,0],['t',true,true,false,false,0],['b',true,false,true,true,0],
      ['b',false,true,false,true,0],['none',true,false,true,true,2],['none',true,true,true,true,2],
      ['r',false,false,true,true,3],['none',true,false,false,true,1],['r',true,false,true,true,3],
      ['r',true,true,true,true,0],['r',false,false,true,true,0],
    ] as const;
    for(const [index,[side,showTitle,values,grid,visible,axes]] of layouts.entries()){
      const settings=records(chart.axes).length?{horizontal:true,vertical:visible,verticalGrid:grid,horizontalGrid:false,
        dataTable:index===4,horizontalTitle:axes%2?label('坐标轴标题','Axis title'):'',
        verticalTitle:axes>1?label('坐标轴标题','Axis title'):''}:undefined;
      const name=label('布局 ','Layout ')+(index+1);
      const preset=button(name,()=>{
        heading.value=showTitle?graphName:'';
        legend.value=side;
        if(!labels.disabled){labels.checked=values;changeLabels=true}
        elementChanges=settings;
        for(const ctrl of presets.children)ctrl.setAttribute('aria-pressed',String(ctrl===preset));
        refresh();
      },undefined,'flat-button');
      const position=({b:'bottom',r:'right',t:'top',none:''} as const)[side];
      preset.replaceChildren(renderOfficeChart({...mapSeries(s=>({...s,dataLabels:{...object(s.dataLabels),showValue:values}})),
        ...previewLayout(settings),title:showTitle?graphName:'',legend:position?{position}:undefined,seriesLegend:!!position}));
      preset.dataset.chartLayout=String(index+1);
      previewOnHover(preset);presets.append(preset);
    }
    controls.prepend(presets);
    labels.oninput=()=>{changeLabels=true};
    controls.oninput=refresh;
  }else{
    const point=typeof drawing.pointIndex==='number'?drawing.pointIndex:undefined;
    const elementKey=stringValue(drawing.partKind)||'chart';
    const seriesMode=['series','point'].includes(elementKey);
    const previous=!seriesMode?object(object(chart.elementAppearance)[elementKey]):point===undefined?scope:object(object(scope.pointColors)[String(point)]);
    panel.classList.add('sheet-chart-format-panel');
    panel.dataset.formatTarget=elementKey;
    const fill=input(label('填充颜色','Fill color'),stringValue(previous.fillColor)||(seriesMode?stringValue(scope.fillColor):'')||'#4279b5','color');
    const line=input(label('线条颜色','Line color'),stringValue(previous.lineColor)||(seriesMode?stringValue(scope.lineColor):'')||'#273443','color');
    const originalFill=fill.value,originalLine=line.value;
    const paints=element('div','sheet-chart-fields'),effects=element('div','sheet-chart-fields'),options=element('div','sheet-chart-fields');
    const current=plots.find(plot=>records(plot.series).some(s=>s.index===scope.index));
    const supportsAxis=elementKey==='series'&&['bar','line','area'].includes(stringValue(current?.type))&&current?.direction!=='bar';
    const smooth=supportsAxis&&current?.type==='line'?check(label('平滑线','Smoothed line'),scope.smooth===true,options):undefined;
    const ids=isList(current?.axisIds)?current.axisIds:[];
    const secondary=records(chart.axes).some(a=>a.position==='right'&&ids.includes(a.id));
    const axis=element('select');
    if(supportsAxis){
      axis.add(new Option(label('主坐标轴','Primary axis'),'primary'));
      axis.add(new Option(label('次坐标轴','Secondary axis'),'secondary'));
      axis.value=secondary?'secondary':'primary';
      axis.setAttribute('aria-label',label('系列绘制在','Plot series on'));
      options.append(field(axis.ariaLabel??'',axis));
    }
    for(const item of [fill,line])item.setAttribute('aria-label',item.placeholder);
    paints.append(field(fill.placeholder,fill),field(line.placeholder,line));
    const shadow=check(label('外部阴影','Outer shadow'),previous.shadow===true,effects);
    const tabs=element('div','actions'),pages=[paints,effects,...(supportsAxis?[options]:[])];
    tabs.setAttribute('role','tablist');
    const select=(i:number)=>pages.forEach((p,n)=>{
      p.hidden=i!==n;itemAt(tabs.children, n).setAttribute('aria-selected',String(i===n));
    });
    pages.forEach((page,i)=>{
      page.setAttribute('role','tabpanel');
      const item=button(itemAt([label('填充与线条','Fill & line'),label('效果','Effects'),label('系列','Series')], i),()=>select(i));
      item.setAttribute('role','tab');tabs.append(item);
    });
    controls.append(tabs,...pages);select(supportsAxis?2:0);
    const refresh=()=>{
      const style:Fields={};
      const action={kind:'sheet.setChartAppearance' as const,...(seriesMode?{seriesIndex:numeric(scope.index),...optionalField('pointIndex',point)}:{element:elementKey})};
      changes=[];
      if(fill.value!==originalFill){style.fillColor=fill.value;changes.push({...action,color:fill.value})}
      if(line.value!==originalLine){style.lineColor=line.value;changes.push({...action,color:line.value,line:true})}
      if(shadow.checked!==(previous.shadow===true)){style.shadow=shadow.checked;changes.push({...action,shadow:shadow.checked})}
      if(smooth&&smooth.checked!==(scope.smooth===true)){
        style.smooth=smooth.checked;
        changes.push({kind:'sheet.setChartElements',seriesIndex:Number(scope.index),smooth:smooth.checked});
      }
      if(supportsAxis&&secondary!==(axis.value==='secondary'))changes.push({kind:'sheet.setChartSecondaryAxis',seriesIndex:Number(scope.index),secondary:!secondary});
      if(!seriesMode){
        render({...chart,elementAppearance:{...object(chart.elementAppearance),[elementKey]:{...previous,...style}}});
        return;
      }
      render(mapSeries(s=>s.index!==scope.index?s:point===undefined?{...s,...style}:
        {...s,pointColors:{...object(s.pointColors),[point]:{...previous,...style}}}));
    };
    controls.oninput=refresh;controls.onchange=refresh;
  }
  if(mode!=='format'){app.popups.open(anchor.getBoundingClientRect(),panel);return}
  const workspace=anchor.closest('.document-ribbon')?.parentElement?.querySelector('.office-workspace');
  if(!workspace)return;
  workspace.querySelector('.sheet-chart-format-panel')?.remove();
  panel.setAttribute('role','complementary');
  panel.onkeydown=event=>{if(event.key==='Escape'){event.stopPropagation();dismiss();anchor.focus()}};
  workspace.append(panel);
  cancel.focus({preventScroll:true});
}

const subtypes:Record<string,[string,string,string][]>={
    bar:[['clustered','簇状柱形图','Clustered'],['stacked','堆积柱形图','Stacked'],['percentStacked','百分比堆积柱形图','100% stacked']],
    line:[['standard','折线图','Line'],['stacked','堆积折线图','Stacked'],['percentStacked','百分比堆积折线图','100% stacked'],
      ['standardMarker','带数据标记的折线图','Line with markers'],['stackedMarker','带标记堆积折线图','Stacked with markers'],['percentStackedMarker','带标记百分比堆积折线图','100% stacked with markers']],
    pie:[['standard','饼图','Pie'],['3d','三维饼图','3-D pie'],['pie','复合饼图','Pie of pie'],['bar','复合条饼图','Bar of pie'],['ring','圆环图','Doughnut']],
    scatter:[['marker','仅带数据标记','Markers'],['smoothMarker','带平滑线和标记','Smooth lines and markers'],['smooth','带平滑线','Smooth lines'],
      ['lineMarker','带直线和标记','Straight lines and markers'],['line','带直线','Straight lines']],
  };

function variantSettings(type:string,variant:string):Fields {
  if(type==='line')return {grouping:variant.replace('Marker',''),markers:variant.endsWith('Marker')};
  if(type==='bar')return {grouping:variant};
  if(type==='scatter')return {scatterStyle:variant};
  if(type==='pie')return {pieVariant:variant};
  return {};
}

export function quickChartGallery(app:Workbench,anchor:HTMLElement,type:string,theme:Fields,onChoose:(variant:string)=>void) {
  const gallery=element('div','menu sheet-chart-gallery');
  gallery.setAttribute('role','dialog');gallery.ariaLabel=anchor.ariaLabel;
  const series=[[2,5,4,7,3],[6,2,3,2,5],[4,3,6,5,8]].slice(0,type==='pie'?1:3).map((values,index)=>({
    index,name:String(index+1),categories:[1,2,3,4,5],values,
    ...(type==='scatter'?{xValues:[1,2,3,4,5],yValues:values}:{}),
  }));
  for(const [variant,zh,en] of subtypes[type]??[]){
    const label=app.language.startsWith('zh')?zh:en;
    const graphic=renderOfficeChart({plots:[{type,direction:'col',series,...variantSettings(type,variant)}]},theme);
    const tile=button(label,()=>{app.popups.close();onChoose(variant)},undefined,'flat-button');
    tile.dataset.variant=variant;
    tile.replaceChildren(graphic,element('span','',label));
    gallery.append(tile);
  }
  app.popups.open(anchor.getBoundingClientRect(),gallery);
  gallery.querySelector('button')?.focus();
}

export function openQuickChart(app:Workbench,anchor:HTMLElement,selection:{sheet:string;range:string},sheetName:string,
  initial:string,types:[string,string][],read:(query:Fields)=>Promise<Fields>,send:(settings:ChartInsert)=>Promise<unknown>,theme:Fields={},initialVariant?:string,navigation=false){
  const area=sheetRange(selection.range);
  if(!area)return;
  const {start,end}=area;
  const text=(cn:string,en:string)=>app.language.startsWith('zh')?cn:en;
  const panel=element('div','menu form-popover sheet-chart-options');
  panel.setAttribute('role','dialog');
  panel.setAttribute('aria-label',text('快速插入图表','Quick chart'));
  const type=element('select');
  type.setAttribute('aria-label',text('图表类型','Chart type'));
  types.forEach(([id,label])=>type.add(new Option(label,id)));
  type.value=initial;
  const header=input(text('首行是标题','First row is header'),'','checkbox');
  const byRow=input(text('按行绘制系列','Series in rows'),'','checkbox');
  const variant=element('select');
  variant.setAttribute('aria-label',text('子类型','Subtype'));
  const populate=()=>{
    const list=subtypes[type.value]??[];
    variant.replaceChildren(...list.map(([key,zh,en])=>new Option(text(zh,en),key)));
    variant.disabled=!list.length;
  };
  type.addEventListener('input',populate);
  populate();
  if(initialVariant&&[...variant.options].some(o=>o.value===initialVariant))variant.value=initialVariant;
  const labelColumn=input(text('首列为分类','First column contains categories'),'','checkbox');
  labelColumn.checked=start.column<end.column;
  labelColumn.disabled=start.column===end.column;
  const target=input(text('图表位置','Chart location'),sheetColumn(Math.min(sheetLimits.columns,end.column+2))+start.row);
  const title=input(text('标题','Title'));
  const summary=element('div','sheet-new-series');
  const sample=element('div','sheet-chart-sample');
  const status=element('small','muted');
  const actions=element('div','actions');
  const ok=button(text('插入','Insert'),()=>{
    const pending=draft;
    if(ok.disabled||!pending)return;
    app.act(async()=>{
      ok.disabled=true;
      try{await send(pending);if(panel.isConnected)app.popups.close()}
      finally{ok.disabled=false}
    });
  },undefined,'primary-button');
  ok.disabled=true;
  const fields=element('div','sheet-chart-fields');
  fields.append(field(type.getAttribute('aria-label')??'',type),field(variant.getAttribute('aria-label')??'',variant),
    field(byRow.placeholder,byRow),field(header.placeholder,header),field(labelColumn.placeholder,labelColumn),
    field(title.placeholder,title),field(target.placeholder,target),summary,sample,status);
  actions.append(button(text('取消','Cancel'),()=>app.popups.close()),ok);
  if(navigation) {
    panel.classList.add('sheet-chart-browser');
    const sidebar=element('nav','sheet-chart-navigation');
    sidebar.ariaLabel=text('图表分类','Chart categories');
    const draw=()=>{
      sidebar.replaceChildren();
      for(const [key,caption] of types){
        const row=button(caption,()=>{
          type.value=key;type.dispatchEvent(new Event('input',{bubbles:true}));draw();
        },undefined,'flat-button');
        row.dataset.chart=key;
        const active=type.value===key;
        row.ariaPressed=String(active);
        sidebar.append(row);
        if(active)for(const [value,zh,en] of subtypes[key]??[]){
          const child=button(text(zh,en),()=>{
            variant.value=value;variant.dispatchEvent(new Event('input',{bubbles:true}));draw();
          },undefined,'flat-button');
          child.dataset.variant=value;child.ariaPressed=String(variant.value===value);
          sidebar.append(child);
        }
      }
    };
    type.addEventListener('change',draw);variant.addEventListener('change',draw);
    draw();panel.append(sidebar);
  }
  panel.append(fields,actions);
  app.popups.open(anchor.getBoundingClientRect(),panel);
  const cells=new Map<string,Fields>();
  const prefix="'"+sheetName.replaceAll("'","''")+"'!";
  const lastRow=Math.min(end.row,start.row+32);
  let draft:ChartInsert|undefined;
  const at=(r:number,c:number)=>cells.get(sheetColumn(c)+r);
  function update(){
    const from=start.row+Number(header.checked);
    const col=start.column+Number(labelColumn.checked);
    const rows=byRow.checked;
    const range=(i:number)=>prefix+(rows?sheetColumn(col)+i+':'+sheetColumn(end.column)+i:
      sheetColumn(i)+from+':'+sheetColumn(i)+end.row);
    const count=rows?end.row-from+1:end.column-col+1;
    const pointCount=rows?end.column-col+1:end.row-from+1;
    const plotted=type.value==='pie'?Math.min(1,count):Math.min(255,count);
    const labels=rows?header.checked:labelColumn.checked;
    const categoriesFormula=labels?range(rows?start.row:start.column):undefined;
    const categories=Array.from({length:Math.min(32,pointCount)},(_,i)=>{
      const cell=rows?at(start.row,col+i):at(from+i,start.column);
      return labels?(cell?.rawValue??cell?.value):i+1;
    });
    const series=Array.from({length:Math.min(rows?lastRow-from+1:32,plotted)},(_,i)=>{
      const pos=rows?from+i:col+i;
      const name=rows?labelColumn.checked&&at(pos,start.column)?.value:header.checked&&at(start.row,pos)?.value;
      const values=categories.map((_,j)=>{const cell=rows?at(pos,col+j):at(from+j,pos);return cell?.rawValue??cell?.value??null});
      return {name:String(name||text('系列','Series')+(i+1)),valuesFormula:range(pos),categories,index:i,values,
        ...(type.value==='scatter'?{xValues:categories,yValues:values}:{})};
    });
    const kind=type.value==='horizontalBar'?'bar':type.value;
    const sub=variant.value;
    const settings=variantSettings(type.value,sub);
    summary.textContent=text('分类 ','Categories ')+(categoriesFormula??text('自动编号','Automatic'))+'\n'+
      series.map(s=>s.name+'　'+s.valuesFormula).join('\n');
    const plots=kind==='combo'?[{type:'bar',series:series.slice(0,1)},{type:'line',series:series.slice(1)}]:
      [{type:kind,direction:type.value==='horizontalBar'?'bar':'col',series,...settings}];
    sample.replaceChildren(renderOfficeChart({title:title.value,legend:{position:'bottom'},seriesLegend:series.length>1,plots},theme));
    const point=sheetAddress(target.value.trim().toUpperCase());
    const error=!point?text('请输入本表中的单元格地址。','Enter a cell on this sheet.'):
      !series.length||!pointCount||plotted!==series.length?text('请选择 1 至 32 个系列。','Choose 1 to 32 series.'):
      kind==='stock'&&count!==3?text('股价图需要最高价、最低价和收盘价三个系列。','Stock needs high, low and close.'):
      kind==='combo'&&count!==2?text('组合图需要两个系列。','Combo needs two series.'):
      kind==='scatter'&&(!labels||categories.some(v=>v==null||!Number.isFinite(Number(v))))?text('散点图需要数值型 X 轴。','Numeric X values required.'):'';
    status.textContent=error||(kind==='pie'&&count>1?text('饼图仅绘制第一个系列。','Pie plots the first series.'):
      pointCount>32?text('预览前 32 项，插入完整范围。','Previewing 32 items. Inserts the entire range.'):'');
    ok.disabled=!!error;
    const specs=series.map(({name,valuesFormula})=>({name,valuesFormula}));
    draft=!point||error?undefined:{name:title.value||type.selectedOptions[0]?.text||type.value,title:title.value,chartType:type.value,...settings,
      ...optionalField('categoriesFormula',categoriesFormula),valuesFormula:itemAt(specs, 0).valuesFormula,seriesName:itemAt(specs, 0).name,extraSeries:specs.slice(1),
      legend:specs.length>1,anchor:{kind:'oneCell',from:{row:point.row,column:point.column,rowOffset:0,columnOffset:0},width:360,height:220}};
  }
  void read({sheet:selection.sheet,rowStart:start.row,columnStart:start.column,rowCount:lastRow-start.row+1,
    columnCount:Math.min(255,end.column-start.column+1)}).then(data=>{
    if(!panel.isConnected)return;
    for(const row of records(data.rows))for(const cell of records(row.cells))cells.set(String(cell.ref),cell);
    const testColumn=start.column+Number(labelColumn.checked);
    const numeric=(row:number)=>['number','date'].includes(stringValue(at(row,testColumn)?.textKind));
    header.checked=!numeric(start.row)&&numeric(start.row+1);
    fields.oninput=update;
    update();
  }).catch((error: unknown)=>{status.textContent=String(error)});
}

/** Use the same series and cached values for both the preview and the portable PNG. */
export async function dashboardSnapshot(sheet:string,range:string,type:string,read:(q:Fields)=>Promise<Fields>,theme:Fields){
  const area=sheetRange(range);
  if(!area||area.sheet)throw new Error('Invalid dashboard range');
  const {start,end}=area,width=end.column-start.column+1,height=end.row-start.row+1;
  if(width<2||height<2||width>33||width*height>10000)throw new Error('Select 2–33 columns with headers and up to 10,000 cells');
  const cells=new Map<string,Fields>();
  for(let offset=0;offset<height;offset+=200){
    const data=await read({sheet,rowStart:start.row+offset,columnStart:start.column,rowCount:Math.min(200,height-offset),columnCount:width});
    for(const row of records(data.rows))for(const c of records(row.cells))cells.set(String(c.ref),c);
  }
  const ref=(i:number,j:number)=>cells.get(sheetColumn(start.column+j)+(start.row+i));
  const rows=Array.from({length:height-1},(_,i)=>i+1);
  const categories=rows.map(r=>ref(r,0)?.value??'');
  const images:HTMLCanvasElement[]=[];
  for(let j=1;j<width;j++){
    const values=rows.map(r=>{
      const c=ref(r,j);
      return c?.textKind==='number'||typeof c?.rawValue==='number'?Number(c.rawValue??c.value):null;
    });
    if(!values.some(v=>typeof v==='number'&&Number.isFinite(v)))continue;
    const name=String(ref(0,j)?.value||sheetColumn(start.column+j));
    const graph=renderOfficeChart({title:name,plots:[{type,direction:'col',series:[{name,index:0,values,categories}]}]},theme);
    images.push(graph);
  }
  const canvas=element('canvas');
  if(!images.length)throw new Error('No numeric columns');
  canvas.width=480*Math.min(2,images.length);canvas.height=270*Math.ceil(images.length/2);
  const ctx=canvas.getContext('2d');
  if (!ctx) throw new Error('Chart rendering requires a 2D canvas');
  ctx.fillStyle='#ffffff';ctx.fillRect(0,0,canvas.width,canvas.height);
  images.forEach((img,i)=>ctx.drawImage(img,(i%2)*480,Math.floor(i/2)*270,480,270));
  return canvas;
}

export function sheetChartStyleStrip(tools:SheetTools,chart:Fields,locked:boolean,send:(changes:ChartChange[])=>Promise<unknown>){
  const strip=element('div','sheet-chart-style-strip');
  const plots=records(chart.plots),series=plots.flatMap(p=>records(p.series));
  const current=numeric(chart.builtInStyle)||1;
  for(let n=Math.min(43,Math.max(1,current-2));n<=Math.min(43,Math.max(1,current-2))+5;n++){
    const name=tools.label(['样式 ','Style '])+n;
    const tile=button(name,()=>tools.app.act(async()=>{
      await send([{kind:'sheet.setChartElements',builtInStyle:n},...series.map(s=>({kind:'sheet.setChartAppearance' as const,seriesIndex:Number(s.index),reset:true}))]);
    }),undefined,'flat-button');
    tile.dataset.chartStyle=String(n);tile.disabled=locked;
    tile.setAttribute('aria-pressed',String(current===n));
    tile.replaceChildren();strip.append(tile);
    requestAnimationFrame(()=>{
      if(!tile.isConnected||!tile.getClientRects().length)return;
      tile.replaceChildren(renderOfficeChart({...chart,builtInStyle:n,plots:plots.map(p=>({...p,
        series:records(p.series).map(s=>({...s,fillColor:undefined,lineColor:undefined}))}))}));
    });
  }
  return strip;
}

export function changeChartGallery(tools:SheetTools,anchor:HTMLElement,chart:Fields,types:readonly OfficeOption[],
  send:(settings:Omit<SourceCommand<'sheet.setChartType'>,'kind'|'sheetId'|'drawingId'>)=>Promise<unknown>){
  const label=(a:string,b:string)=>tools.label([a,b]);
  const panel=element('div','menu form-popover sheet-chart-options sheet-chart-browser');
  panel.setAttribute('role','dialog');panel.ariaLabel=label('更改图表类型','Change chart type');
  const plots=records(chart.plots),series=plots.flatMap(p=>records(p.series));
  const frame=element('div','sheet-chart-fields'),preview=element('div','sheet-chart-sample');
  const heading=element('strong','',panel.ariaLabel);
  const type=element('select'),sub=element('select');
  type.ariaLabel=label('图表类型','Chart type');sub.ariaLabel=label('子类型','Subtype');
  const note=element('small');
  const buttons=element('div','actions');
  const cancel=button(tools.app.tr('cancel'),()=>tools.app.popups.close(true));
  const settings=()=>({chartType:type.value,...variantSettings(type.value,sub.value)});
  const save=button(tools.app.tr('confirm'),()=>tools.app.act(async()=>{
    save.disabled=true;
    try{await send(settings());if(panel.isConnected)tools.app.popups.close(true)}
    finally{save.disabled=false}
  }),undefined,'primary-button');
  const update=()=>{
    const kind=type.value;
    const valid=kind==='pie'?series.length===1:kind==='combo'?series.length===2:kind==='stock'?series.length===3:
      kind!=='scatter'||series.every(s=>isList(s.rawCategories)&&s.rawCategories.some(n=>typeof n==='number')&&s.rawCategories.every(n=>n==null||typeof n==='number'));
    save.disabled=!valid;
    note.textContent=valid?'':kind==='scatter'?label('散点图需要数值分类。','Scatter requires numeric categories.'):
      label('此类型所需系列数为 ','Required number of series ')+({pie:1,combo:2,stock:3})[kind];
    const projected=kind==='combo'?[{type:'bar',series:series.slice(0,1)},{type:'line',series:series.slice(1)}]:
      [{type:kind==='horizontalBar'?'bar':kind,direction:kind==='horizontalBar'?'bar':'col',...settings(),
        series:kind==='scatter'?series.map(s=>({...s,xValues:s.categories,yValues:s.values})):series}];
    preview.replaceChildren(...(valid?[renderOfficeChart({...chart,plots:projected})]:[]));
  };
  const populate=()=>{
    const list=subtypes[type.value]??[];
    sub.replaceChildren(...list.map(([key,zh,en])=>new Option(label(zh,en),key)));
    sub.disabled=!list.length;
    update();
  };
  for(const [id,text] of types)type.add(new Option(tools.label(text),id));
  type.value=plots.length===2?'combo':plots[0]?.direction==='bar'?'horizontalBar':stringValue(plots[0]?.type);
  if(!type.value)type.selectedIndex=0;
  type.onchange=populate;sub.onchange=update;populate();
  buttons.append(cancel,save);frame.append(heading,field(type.ariaLabel,type),field(sub.ariaLabel,sub),note,buttons);
  panel.append(frame,preview);tools.app.popups.open(anchor.getBoundingClientRect(),panel);
}
