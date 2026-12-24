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
import { optionalField, itemAt, isList } from '@mokrew/contracts/field-values';
import { isNumberList } from './sheet-inputs.js';
import {seriesErrors,trendCurve,plotCurve} from './sheet-chart-statistics.js';
import { element } from '@mokrew/workbench/ui/elements';
import { numeric, object, records, stringValue } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';
import { renderOfficeChart as renderSlideChart } from '@mokrew/document/ui/office-chart';
import { chartDateAxis, paintChartEquationLabels, paintLinearTrendline, paintRadarChart, paintStockChart, readChartTrendlines } from '@mokrew/document/ui/office-chart-special';
import type { ChartSeries } from '@mokrew/document/ui/office-chart-special';
import { chartDataLabelOptions, chartValueScales, paintChartDataLabels } from '@mokrew/document/ui/office-chart-presentation';
import { chartCanvasHeight, chartCanvasWidth, chartPoint } from '@mokrew/document/ui/office-chart-hit';
import type { ChartHitList } from '@mokrew/document/ui/office-chart-hit';
import { sheetChartScale } from '@mokrew/document/ui/sheet-chart-scale';

const standardColors = ['#4279b5', '#d27645', '#408370', '#8a63a1', '#b79c46', '#6890a1'];
const dataPoints = (value: unknown): unknown[] => {
  if (isList(value)) return value.map(point => typeof point === 'object' ? object(point).value ?? object(point).text : point);
  const data = object(value);
  return dataPoints(data.values ?? data.points ?? []);
};

export function renderOfficeChart(chart: Fields, theme: Fields = {}, hits?:ChartHitList): HTMLCanvasElement {
  const canvas = element('canvas', 'office-chart');
  const width = chartCanvasWidth, height = chartCanvasHeight;
  const appearance = object(chart.chartAppearance);
  if (chart.format === 'chartex') canvas.dataset.chartFormat = 'chartex';
  const ratio = appearance.plot ? 2 : 1;
  canvas.width = width * ratio;
  canvas.height = height * ratio;
  const title = stringValue(chart.title) || (chart.format==='classic'?'':stringValue(chart.name));
  canvas.setAttribute('role', 'img');
  canvas.setAttribute('aria-label', title || 'Chart');
  const context = canvas.getContext('2d');
  if (!context) return canvas;
  context.scale(ratio,ratio);
  const plots = records(chart.plots);
  const themeColors=object(theme.colors??chart.themeColors??theme);
  const accents=Array.from({length:6},(_,i)=>stringValue(themeColors['accent'+(i+1)])).filter(c=>/^#[0-9a-f]{6}$/iu.test(c));
  const customColors = records(object(chart.colorStyle).colors).flatMap(color => {
    const value = stringValue(color.value);
    const source = color.kind === 'schemeClr' ? stringValue(themeColors[value]??theme[value]).replace(/^#/u,'') : color.kind === 'sysClr'
      ? stringValue(color.lastColor) : color.kind === 'srgbClr' ? value : '';
    return /^[\da-f]{6}$/iu.test(source) ? ['#' + source] : [];
  });
  const baseColors=customColors.length?customColors:accents.length?accents:standardColors;
  // A linked chart color style supplies its own cycle. Rotating or tinting it
  // by the legacy built-in style changes both series and legend colors.
  const styleId=customColors.length?0:Math.max(0,numeric(chart.builtInStyle)-1);
  const palette=baseColors.map((_,i)=>{
    const color=itemAt(baseColors, (styleId+i)%baseColors.length);
    if(styleId<baseColors.length)return color;
    const raw=parseInt(color.slice(1),16);
    return 'rgb('+[16,8,0].map(shift=>Math.round(.7*((raw>>shift)&255)+.3*255)).join(',')+')';
  });
  const source: Fields[] = plots.length ? plots.flatMap(plot => records(plot.series).filter(series=>!series.hidden).map(series => ({
    ...series, mode: plot.type, axisIds: plot.axisIds, dataLabels: chartDataLabelOptions(series, plot),
  }))) : records(chart.series);
  const blank = stringValue(chart.displayBlanksAs);
  const preserveGaps = chart.format === 'classic' && (blank === 'gap' || blank === 'span');
  const series = source.map((item,index) => {
    const sourceIndices = isNumberList(item.sourceIndices) ? item.sourceIndices : undefined;
    const raw = dataPoints(isList(item.yValues) && item.yValues.length ? item.yValues : item.values);
    return {
      index: typeof item.index === 'number' ? item.index : index,
      label: stringValue(item.name ?? item.title),
      fillColor:stringValue(item.fillColor),lineColor:stringValue(item.lineColor),
      pointLine:(n:number)=>stringValue(object(object(item.pointColors)[String(sourceIndices ? sourceIndices[n] : n)]).lineColor),
      shadow:(n:number)=>item.shadow===true||object(object(item.pointColors)[String(sourceIndices ? sourceIndices[n] : n)]).shadow===true,
      pointColor:(n:number)=>stringValue(object(object(item.pointColors)[String(sourceIndices ? sourceIndices[n] : n)]).fillColor),
      labels: dataPoints(item.categories ?? item.categoryValues ?? item.xValues).map(value => String(value ?? '')),
      mode: stringValue(item.mode),
      smooth:item.smooth===true,
      fits:records(item.trendlines),
      trendlines: readChartTrendlines(item.trendlines),
      axisIds: isList(item.axisIds) ? item.axisIds : [],
      errors: records(item.errorBars),
      dataLabels: object(item.dataLabels),
      coordinates: dataPoints(item.xValues ?? item.categories ?? item.categoryValues),
      missing: new Set(preserveGaps ? raw.flatMap((value,index) => value == null || value === '' ? [index] : []) : []),
      values: raw.map(value => {
        const amount = typeof value === 'string' ? Number(value) : numeric(value);
        return Number.isFinite(amount) ? amount : 0;
      }),
    };
  }).filter(item => item.values.length);
  const appearanceOf=(name:string)=>object(object(chart.elementAppearance)[name]);
  const backdrop=(name:string,x:number,y:number,w:number,h:number)=>{
    const a=appearanceOf(name);
    context.save();
    if(a.shadow){context.shadowColor='#0006';context.shadowBlur=5;context.shadowOffsetY=4}
    if(a.fillColor||name==='chart'){
      context.fillStyle=stringValue(a.fillColor)||'#fff';context.fillRect(x,y,w,h);
    }
    if(a.lineColor){context.strokeStyle=String(a.lineColor);context.lineWidth=2;context.strokeRect(x+1,y+1,w-2,h-2)}
    context.restore();
  }
  backdrop('chart',0,0,width,height);
  if(title)backdrop('title',10,5,width-20,29);
  const titleRun=records(records(chart.titleParagraphs)[0]?.runs)[0]??{};
  context.fillStyle=stringValue(titleRun.color)||'#273443';
  context.textAlign = 'center';
  context.font=(titleRun.italic?'italic ':'')+(titleRun.bold?'bold ':'')+(Number(titleRun.fontSize)*4/3||18)+'px '+((titleRun.fontFamily||chart.themeFont)?JSON.stringify(titleRun.fontFamily||chart.themeFont)+', sans-serif':'sans-serif');
  context.fillText(title, width / 2, 25, width - 24);
  if (title) hits?.push({kind:'title',box:[10,5,width-20,29],label:title});
  if (!series.length) return canvas;
  if (appearance.plot === 'column' || appearance.plot === 'line') {
    return renderSlideChart(chart,theme);
  }
  const kind = stringValue(chart.chartType ?? plots[0]?.type ?? chart.type).toLowerCase();
  const first = itemAt(series, 0);
  const plot=plots[0]??{};
  canvas.dataset.subtype=stringValue(plot.pieVariant||plot.scatterStyle||plot.grouping||plot.type);
  canvas.dataset.chartAccent=palette[0];
  if (kind === 'radar') { paintRadarChart(context, width, height, series, palette,hits); return canvas }
  if (kind === 'stock') { paintStockChart(context, width, height, chart, series,hits); return canvas }
  if (kind.includes('pie') || kind.includes('doughnut')) {
    const total = first.values.reduce((sum, value) => sum + Math.max(0, value), 0);
    if (!total) return canvas;
    const ring=kind.includes('doughnut')||plot.pieVariant==='ring';
    const raised=plot.pieVariant==='3d',split=kind==='of-pie'||plot.pieVariant==='pie'||plot.pieVariant==='bar';
    const labels=first.dataLabels;
    const labeled=!labels.hidden && !split && !raised && !ring &&
      !!(labels.showPercent||labels.showValue||labels.showCategory||labels.showSeries);
    const topLegend=labeled && object(chart.legend).position==='top';
    const centered=labeled && (!chart.legend||topLegend);
    const centerX=width*(split?.25:centered?.5:.42),centerY=topLegend?193:172,radius=split?87:topLegend?91:111;
    const annotations:{text:string; x:number; y:number; side:number}[]=[];
    const overrides=new Map(records(labels.points).map(entry=>[entry.index,entry]));
    let cumulative=0;
    if(raised){
      context.save();context.translate(centerX,centerY);context.scale(1,.7);context.translate(-centerX,-centerY);
      context.fillStyle='#375578';context.beginPath();context.arc(centerX,centerY+16,radius,0,Math.PI*2);context.fill();
    }
    hits?.push({kind:'plot',box:[centerX-radius,centerY-radius,radius*2,radius*2]});
    let angle = -Math.PI / 2;
    for (const [index, value] of first.values.entries()) {
      const end = angle + Math.max(0, value) / total * Math.PI * 2;
      context.fillStyle = first.pointColor(index)||itemAt(palette, index % palette.length);
      context.beginPath();
      context.moveTo(centerX,centerY);
      context.arc(centerX,centerY,radius,angle,end);
      context.fill();
      if(labeled && end>angle){
        const point=overrides.get(index);
        // Round cumulative boundaries, not the individual fractions. This
        // keeps the final sum at 100%, including the 3:2:2 split (43,28,29).
        const before=Math.round(cumulative/total*100);
        cumulative+=value;
        const percent=Math.round(cumulative/total*100)-before;
        if(!point?.hidden){
          const text=[labels.showSeries&&first.label,labels.showCategory&&first.labels[index],
            labels.showValue&&String(value),labels.showPercent&&percent+'%'].filter(Boolean).join(stringValue(labels.separator)||', ');
          const middle=(angle+end)/2;
          const position=point?.position??labels.position;
          const inside=position==='ctr'||position==='inEnd'||position==='inBase';
          const distance=inside?radius*.63:radius+12;
          const cosine=Math.cos(middle);
          if(text)annotations.push({text,x:centerX+cosine*distance,y:centerY+Math.sin(middle)*distance,
            side:inside||Math.abs(cosine)<.05?0:Math.sign(cosine)});
        }
      }
      if (hits && end>angle) {
        const start=angle;
        const middle=(start+end)/2;
        hits.push({kind:'point',seriesIndex:first.index,pointIndex:index,...optionalField('label', first.labels[index]),
          box:[centerX+Math.cos(middle)*radius*.65-10,centerY+Math.sin(middle)*radius*.65-10,20,20],
          contains(x,y) {
            const theta=Math.atan2(y-centerY,x-centerX);
            const corrected=theta < -Math.PI/2 ? theta+2*Math.PI : theta;
            return Math.hypot(x-centerX,y-centerY)<=radius && corrected>=start && corrected<=end;
          }});
      }
      angle = end;
    }
    if(raised)context.restore();
    if(ring){
      context.fillStyle='#fff';context.beginPath();context.arc(centerX,centerY,radius*(numeric(plot.holeSize)||52)/100,0,Math.PI*2);context.fill();
    }
    if(split&&first.values.length>1){
      const extra=first.values.slice(-2),sum=extra.reduce((a,b)=>a+Math.max(0,b),0)||1;
      let start=-Math.PI/2,y=centerY-48;
      for(const [i,v] of extra.entries()){
        const fraction=Math.max(0,v)/sum;
        context.fillStyle=itemAt(palette, (first.values.length-2+i)%palette.length);
        if(plot.pieVariant==='bar'){context.fillRect(width*.51,y,40,96*fraction);y+=96*fraction}
        else{
          context.beginPath();context.moveTo(width*.55,centerY);context.arc(width*.55,centerY,46,start,start+fraction*Math.PI*2);context.fill();
          start+=fraction*Math.PI*2;
        }
      }
    }
    if(annotations.length){
      context.save();
      context.fillStyle='#333';
      context.textBaseline='middle';
      canvas.setAttribute('aria-description',annotations.map(a=>a.text).join(' · '));
      const bottom=height-10,top=topLegend?73:40;
      for(const side of [-1,0,1]){
        const group=annotations.filter(a=>a.side===side).sort((a,b)=>a.y-b.y);
        const step=Math.min(17,(bottom-top)/Math.max(1,group.length-1));
        context.font=Math.min(15,Math.max(9,step-1))+'px sans-serif';
        context.textAlign=side===0?'center':side<0?'right':'left';
        let prev=top-step;
        group.forEach((label,i)=>{
          const y=Math.min(bottom-step*(group.length-1-i),Math.max(prev+step,label.y));
          const available=side<0?label.x-5:side>0?(centered?width-5:width*.65-5)-label.x:radius*1.1;
          context.fillText(label.text,label.x,y,Math.max(1,available));
          prev=y;
        });
      }
      context.restore();
    }
    if(labeled&&!chart.legend)return canvas;
    context.textAlign = 'left';
    context.font = '14px sans-serif';
    if(topLegend){
      const entries=first.labels.slice(0,12);
      const slot=(width-24)/Math.max(1,entries.length);
      const sizes=entries.map(label=>Math.min(slot,context.measureText(label).width+27));
      let x=(width-sizes.reduce((a,b)=>a+b,0))/2;
      entries.forEach((label,index)=>{
        const w=itemAt(sizes, index);
        context.fillStyle=first.pointColor(index)||itemAt(palette, index%palette.length);
        context.fillRect(x+4,46,10,10);
        context.fillStyle='#334052';
        context.fillText(label,x+18,56,w-22);
        hits?.push({kind:'legend',box:[x,40,w,20],label,seriesIndex:first.index});
        x+=w;
      });
      return canvas;
    }
    first.labels.slice(0, 12).forEach((label, index) => {
      const y = 60 + index * 19;
      context.fillStyle = first.pointColor(index)||itemAt(palette, index % palette.length);
      context.fillRect(width * .65, y - 11, 12, 12);
      context.fillStyle = '#334052';
      context.fillText(label, width * .65 + 18, y, width * .33);
      hits?.push({kind:'legend',box:[width*.65,y-14,width*.34,18],label,seriesIndex:first.index});
    });
    return canvas;
  }
  const legend = chart.seriesLegend === true && chart.legend && series.some(item => item.label);
  if (legend) canvas.setAttribute('aria-description', series.map(item => item.label).filter(Boolean).join(' · '));
  const equations = (titles: string[]) => {
    if (!titles.length) return;
    paintChartEquationLabels(context, width, titles);
    canvas.setAttribute('aria-description', [canvas.getAttribute('aria-description'), ...titles].filter(Boolean).join(' · '));
  };
  if (plots[0]?.direction === 'bar' || kind.includes('scatter')) {
    const axes = chart.workbookDateSystem !== undefined ? records(chart.axes).filter(axis => axis.type === 'value') : [];
    if (plots[0]?.direction === 'bar') horizontalBars(context, width, height, series, !!legend, palette,hits,axes[0]);
    else equations(scatterPlot(context, width, height, series, !!legend, palette,hits,stringValue(plot.scatterStyle)||'marker',axes));
    if (legend) plainLegend(context, width, height, series, palette,'bottom',hits);
    return canvas;
  }
  const legendPosition = stringValue(object(chart.legend).position) || 'bottom';
  const left = legend && legendPosition === 'left' ? 148 : 58;
  const side=records(chart.axes).find(a=>a.position==='right');
  const across=side&&records(chart.axes).find(a=>a.id===side.crossesAxisId);
  const top = (legend && legendPosition === 'top' ? 69 : chart.titleOverlay ? 12 : 45)+(across&&!across.hidden?across.title?35:19:0);
  const tableRows=chart.dataTable?Math.min(4,series.length):0;
  const bottom = height - (legend && legendPosition === 'bottom' ? 65 : 47)-tableRows*16;
  const axes=records(chart.axes),vertical=axes.find(a=>a.position==='left'),horizontal=axes.find(a=>a.position==='bottom');
  const stacked=plots.length===1&&(plot.grouping==='stacked'||plot.grouping==='percentStacked');
  const starts:number[][]=[];
  if(stacked){
    const positive:number[]=[],negative:number[]=[],total:number[]=[];
    for(const item of series)item.values.forEach((v,i)=>{total[i]=(total[i]??0)+Math.abs(v)});
    for(const item of series){
      const base:number[]=[];starts.push(base);
      item.values=item.values.map((v,i)=>{
        const cumulative=v>=0?positive:negative;
        base[i]=cumulative[i]??0;
        return cumulative[i]=base[i]+(plot.grouping==='percentStacked'?v/(total[i]||1):v);
      });
    }
  }
  const deviations=series.map(item=>seriesErrors(item,item.errors));
  const forecast=(fit?:Fields)=>Boolean(fit?.forward||fit?.backward);
  const lines=series.map(item=>item.fits.filter(f=>f.type==='exp'||f.type==='movingAvg'||
    f.type==='linear'&&forecast(f)).map(f=>({...trendCurve(item,f,i=>i+1),forecast:forecast(f)})));
  const scaled=series.map((item,i)=>({...item,errors:[],values:[...item.values,
    ...itemAt(deviations, i).flatMap(v=>[v.low,v.high]),...itemAt(lines, i).flatMap(line=>line.points.map(p=>p.y))]}));
  const scales = chartValueScales(chart, scaled, top, bottom);
  for (const item of series) if (scales.forSeries(item).logarithmicBase)
    item.values.forEach((value, index) => { if (value <= 0) item.missing.add(index) });
  const right = width - (legend && legendPosition === 'right' ? 115 : 23) - (scales.second ? side?.title?54:36 : 0);
  hits?.push({kind:'plot',box:[left,top,right-left,bottom-top]},
    {kind:'axis',box:[0,top,left,bottom-top],label:'value'},
    {kind:'axis',box:[left,bottom,right-left,29],label:'category'});
  if (scales.second) hits?.push({kind:'axis',box:[right,top,36,bottom-top],label:'secondary'});
  backdrop('plot',left,top,right-left,bottom-top);
  const count = Math.max(...series.map(item => item.values.length));
  const future=Math.max(0,...series.flatMap(s=>s.fits.map(f=>Math.min(1000,Number(f.forward)||0))));
  const past=Math.max(0,...series.flatMap(s=>s.fits.map(f=>Math.min(1000,Number(f.backward)||0))));
  const step = (right - left) / Math.max(1, count+past+future);
  const firstCategory=left+(past+.5)*step;
  const dates = chartDateAxis(chart, series);
  canvas.dataset.categoryAxis = dates ? 'date' : 'category';
  canvas.dataset.valueAxisBounds = [scales.first.minimum, scales.first.maximum].join(':');
  if (scales.second) canvas.dataset.secondaryAxisBounds = [scales.second.minimum, scales.second.maximum].join(':');
  const xAt = (item: ChartSeries, index: number) => {
    const time = dates?.ratio(item.labels[index]);
    return firstCategory + step * (time === undefined ? index : time * (count-1));
  };
  context.font = '12px sans-serif';
  for (let index = 0; index <= 4; index++) {
    const { minimum, maximum } = scales.first;
    const tick = scales.first.tick?.(index / 4) ?? minimum + (maximum - minimum) * index / 4;
    const y = scales.first.number(tick);
    if(vertical?.minorGridlines&&index){
      context.strokeStyle='#eef1f5';
      for(let sub=1;sub<=4;sub++){
        const fraction=(index-sub/5)/4;
        const at=scales.first.number(scales.first.tick?.(fraction)??minimum+(maximum-minimum)*fraction);
        context.beginPath();context.moveTo(left,at);context.lineTo(right,at);context.stroke();
      }
    }
    context.strokeStyle = stringValue(vertical?.gridColor)||'#dbe2eb';
    if(vertical?.majorGridlines!==false){context.beginPath(); context.moveTo(left,y); context.lineTo(right,y); context.stroke();}
    context.fillStyle = '#5a6878'; context.textAlign = 'right';
    if(!vertical?.hidden)context.fillText(Number(tick.toPrecision(3)).toString(), left - 5, y + 4);
    if (scales.second) {
      const side = scales.second;
      const alternate = side.tick?.(index / 4) ?? side.minimum + (side.maximum - side.minimum) * index / 4;
      context.fillStyle = '#956459';
      context.textAlign = 'left';
      context.fillText(Number(alternate.toPrecision(3)).toString(), right + 8, side.number(alternate) + 4);
    }
  }
  if(horizontal?.lineColor&&!horizontal.hidden)plotGridLine(context,left,bottom,right,bottom,stringValue(horizontal.lineColor));
  if(vertical?.lineColor&&!vertical.hidden)plotGridLine(context,left,top,left,bottom,stringValue(vertical.lineColor));
  for(let r=0;r<tableRows;r++){
    const y=bottom+20+r*16;
    const item=itemAt(series, r);
    if(chart.dataTableKeys){
      context.fillStyle=item.lineColor||item.fillColor||itemAt(palette, r%palette.length);
      context.fillRect(left-53,y+5,8,7);
    }
    context.textAlign='right';context.fillStyle='#334155';context.fillText(item.label,left-3,y+12,40);
  }
  for(let i=0;i<count;i++){
    const x=xAt(first,i);
    if(horizontal?.majorGridlines)plotGridLine(context,x,top,x,bottom,stringValue(horizontal.gridColor));
    if(horizontal?.minorGridlines&&i>0){
      const middle=(x+xAt(first,i-1))/2;
      plotGridLine(context,middle,top,middle,bottom,'#eef1f5');
    }
    const values=series.filter(s=>!s.missing.has(i)&&s.values[i]!==undefined).map(s=>scales.first.number(itemAt(s.values, i)));
    if(!values.length)continue;
    context.strokeStyle='#64748b';context.lineWidth=1;
    if(plot.dropLines||plot.hiLowLines){
      context.beginPath();context.moveTo(x,Math.min(...values));
      context.lineTo(x,plot.dropLines?bottom:Math.max(...values));context.stroke();
    }
    if(plot.upDownBars&&values.length>=2){
      const a=itemAt(values, 0),b=itemAt(values,values.length-1),w=Math.min(48,step/(1+Number(plot.barGap??150)/100));
      context.fillStyle=b<a?'#f4fafb':'#62819c';context.fillRect(x-w/2,a,w,b-a);context.strokeRect(x-w/2,a,w,b-a);
    }
    for(let r=0;r<tableRows;r++){
      const y=bottom+20+r*16;
      context.strokeStyle='#b3c1ca';context.strokeRect(x-step/2,y,step,16);
      context.textAlign='center';context.fillStyle='#334155';context.fillText(String(itemAt(series, r).values[i]??''),x,y+12,step);
    }
  }
  if(horizontal?.title){context.fillStyle='#475569';context.textAlign='center';context.fillText(String(horizontal.title),(left+right)/2,bottom+34+tableRows*16)}
  if(vertical?.title){
    context.save();context.translate(11,(top+bottom)/2);context.rotate(-Math.PI/2);context.fillStyle='#475569';context.textAlign='center';
    context.fillText(String(vertical.title),0,0);context.restore();
  }
  if(scales.second&&side?.title){
    context.save();context.translate(right+47,(top+bottom)/2);context.rotate(Math.PI/2);
    context.fillStyle='#475569';context.textAlign='center';context.fillText(String(side.title),0,0);context.restore();
  }
  if(across&&!across.hidden){
    context.fillStyle='#475569';context.textAlign='center';
    for(const [i,caption] of first.labels.entries())context.fillText(caption,xAt(first,i),top-5,step);
    if(across.title)context.fillText(String(across.title),(left+right)/2,top-22);
  }
  const dataLabels: string[] = [];
  context.save();
  context.beginPath(); context.rect(left - 2, top - 3, right - left + 4, bottom - top + 6); context.clip();
  for (const [line, item] of series.entries()) {
    const scale = scales.forSeries(item), mapY = scale.number, baseline = scale.baseline;
    const fill=item.fillColor||itemAt(palette, line%palette.length);
    context.fillStyle=fill;
    context.strokeStyle=item.lineColor||fill;
    const mode = plots.length > 1 ? item.mode : kind;
    if (mode.includes('line') || mode.includes('area')) {
      const segments: { x: number; y: number; index:number }[][] = [];
      let segment: typeof segments[number] | undefined;
      for (const [index,value] of item.values.entries()) {
        if (item.missing.has(index)) { if (blank === 'gap') segment = undefined; continue }
        if (!segment) { segment = []; segments.push(segment) }
        const x = xAt(item,index),y=mapY(value);
        segment.push({x,y,index});
        chartPoint(hits,item.index,index,item.labels[index],x-5,y-5,10,10);
      }
      for (const points of segments) {
        const first = itemAt(points, 0), last = itemAt(points,points.length-1);
        if (mode.includes('area')) {
          context.save();
          context.globalAlpha = .35;
          context.beginPath();
          context.moveTo(first.x, mapY(baseline));
          for (const point of points) context.lineTo(point.x,point.y);
          context.lineTo(last.x, mapY(baseline));
          context.closePath();
          context.fill();
          context.restore();
        }
        context.lineWidth = 2.5;
        plotCurve(context,points,item.smooth);
        for (const point of points) {
          if(plot.markers===false)continue;
          context.fillStyle=item.pointColor(point.index)||fill;
          context.beginPath(); context.arc(point.x,point.y,3.5,0,Math.PI*2); context.fill();
          const outline=item.pointLine(point.index);
          if(outline){context.save();context.strokeStyle=outline;context.stroke();context.restore()}
        }
      }
    } else {
      const bar = Math.min(stacked?50:30, step * .76 / (stacked?1:series.length));
      item.values.forEach((value,index)=>{
        if (scale.logarithmicBase && value <= 0) return;
        const from=starts[line]?.[index]??baseline;
        const x=xAt(item,index)+(stacked?-.5:line-series.length/2)*bar,y=Math.min(mapY(from),mapY(value));
        const height=Math.abs(mapY(value)-mapY(from));
        context.fillStyle=item.pointColor(index)||fill;
        context.save();
        if(!item.shadow(index)&&['Soft','Deep'].includes(String(chart.themeEffect))){context.shadowColor=chart.themeEffect==='Deep'?'#0006':'#0003';context.shadowBlur=5;context.shadowOffsetY=3}
        if(item.shadow(index)) {context.shadowColor='#0005';context.shadowBlur=4;context.shadowOffsetX=2;context.shadowOffsetY=2}
        context.fillRect(x,y,bar,height);
        const stroke=item.pointLine(index)||item.lineColor;
        if(stroke){context.strokeStyle=stroke;context.strokeRect(x,y,bar,height)}
        context.restore();
        if (!item.missing.has(index)) chartPoint(hits,item.index,index,item.labels[index],x,y,bar,height);
      });
    }
    const shift = mode.includes('line') || mode.includes('area') ? 0 : (line - (series.length - 1) / 2) * Math.min(30, step * .76 / series.length);
    const x = (index: number) => xAt(item, index) + shift;
    for(const error of itemAt(deviations, line)){
      const at=x(error.index),a=mapY(error.low),b=mapY(error.high);
      context.strokeStyle='#6b5260';context.lineWidth=1;
      context.beginPath();context.moveTo(at,a);context.lineTo(at,b);
      if(error.caps)for(const y of [a,b]){context.moveTo(at-4,y);context.lineTo(at+4,y)}
      context.stroke();
    }
    context.save();context.strokeStyle='#865363';context.lineWidth=2;context.setLineDash([6,4]);
    for(const path of itemAt(lines, line))plotCurve(context,path.points.map(p=>({x:firstCategory+(p.x-1)*step,y:mapY(p.y)})));
    context.restore();
    const points=records(item.dataLabels.points);
    const labels=points.length?{...item,dataLabels:{...item.dataLabels,points:points.map(point=>{
      const sourceIndices=source[line]?.sourceIndices;
      const i=isList(sourceIndices)?sourceIndices.indexOf(point.index):Number(point.index);
      if(i<0||point.hidden||object(point.textSource).value||point.showValue===undefined&&point.showCategory===undefined)
        return {...point,index:i};
      const text=[point.showCategory&&item.labels[i],point.showValue&&String(item.values[i]??'')].filter(Boolean).join(' · ');
      return {...point,index:i,textSource:{value:text},hidden:!text};
    })}}:item;
    dataLabels.push(...paintChartDataLabels(context,labels,x,scale,top,value=>dates?.label(value)||value));
  }
  context.restore();
  context.fillStyle = '#5a6878';
  context.textAlign = 'center';
  if(!horizontal?.hidden)for (const [index, label] of first.labels.entries()) if (step >= 14 || index % Math.ceil(50 / step) === 0) {
    context.fillText(dates?.label(label) || label, xAt(first, index), bottom + 17, Math.max(25, step - 3));
  }
  if (legend) plainLegend(context, width, height, series, palette, legendPosition,hits);
  if (dataLabels.length) canvas.setAttribute('aria-description', [canvas.getAttribute('aria-description'), ...dataLabels].filter(Boolean).join(' · '));
  equations(series.flatMap((item,index) => {
    // Forecast paths were painted above to include the extrapolated range.
    // Only the remaining fits still need a line segment.
    const trendlines=item.trendlines.filter((_,i)=>!forecast(item.fits[i]));
    const current=paintLinearTrendline(context,{...item,trendlines},i=>i+1,i=>xAt(item,i),scales.forSeries(item).number);
    const labels=itemAt(lines, index).flatMap(line=>line.forecast&&line.equation?[line.equation]:[]);
    return [...current,...labels];
  }));
  return canvas;
}

function plainLegend(context: CanvasRenderingContext2D, width: number, height: number, series: ChartSeries[], palette: string[],
  position = 'bottom',hits?:ChartHitList) {
  const items = series.slice(0, 6), left = 58, slot = (width - 81) / items.length;
  context.textAlign = 'left';
  context.font = '12px sans-serif';
  for (const [index, item] of items.entries()) {
    const side = position === 'right' || position === 'left';
    const x = position === 'left' ? 14 : position === 'right' ? width - 104 : left + slot * index;
    const y = position === 'top' ? 40 : side ? 50 + index * 18 : height - 21;
    context.fillStyle = item.fillColor||itemAt(palette, index % palette.length);
    context.fillRect(x, y, 11, 11);
    context.fillStyle = '#334052';
    context.fillText(item.label, x + 16, y + 9, side ? 84 : slot - 20);
    hits?.push({kind:'legend',box:[x-3,y-3,side?101:slot-2,17],label:item.label,seriesIndex:item.index});
  }
}

function horizontalBars(context: CanvasRenderingContext2D, width: number, height: number, series: (ChartSeries & {missing?:ReadonlySet<number>})[], legend: boolean,
  palette: string[],hits?:ChartHitList,axis?:Fields): void {
  const left = 110, right = width - 25, top = 46, bottom = height - (legend ? 65 : 43);
  const values = series.flatMap(series => series.values);
  const max = Math.max(1, ...values), min = Math.min(0, ...values);
  const scale = sheetChartScale(axis, values, left, right, min, max);
  const x = scale?.number ?? ((value: number) => left + (value - min) / (max - min) * (right - left));
  const baseline = x(scale?.baseline ?? 0);
  const count = Math.max(...series.map(item => item.values.length));
  const band = (bottom - top) / count, bar = Math.min(26, band * .82 / series.length);
  hits?.push({kind:'plot',box:[left,top,right-left,bottom-top]},
    {kind:'axis',box:[0,top,left,bottom-top],label:'category'},
    {kind:'axis',box:[left,bottom,right-left,27],label:'value'});
  context.font = '12px sans-serif';
  context.textAlign = 'center';
  for (let tick = 0; tick < 5; tick++) {
    const value = scale?.tick(tick / 4) ?? min + (max - min) * tick / 4;
    plotGridLine(context, x(value), top, x(value), bottom);
    context.fillStyle = '#5a6878';
    context.fillText(String(Number(value.toPrecision(3))), x(value), bottom + 16);
  }
  for (const [number, item] of series.entries()) {
    item.values.forEach((value,index)=>{
      context.fillStyle=item.pointColor?.(index)||item.fillColor||itemAt(palette, number%palette.length);
      if (scale?.logarithmicBase && value <= 0) return;
      const left=Math.min(baseline,x(value)),y=top+band*(index+.5)+(number-series.length/2)*bar;
      const width=Math.abs(x(value)-baseline);
      context.fillRect(left,y,width,bar);
      if (!item.missing?.has(index)) chartPoint(hits,item.index,index,item.labels[index],left,y,width,bar);
    });
  }
  context.fillStyle = '#5a6878';
  context.textAlign = 'right';
  series[0]?.labels.forEach((title, index) => context.fillText(title, left - 7, top + band * (index + .5) + 4, left - 14));
}

function scatterPlot(context: CanvasRenderingContext2D, width: number, height: number, series: ChartSeries[], legend: boolean,
  palette: string[],hits?:ChartHitList,style='marker',axes:Fields[]=[]): string[] {
  const left = 58, top = 45, bottom = height - (legend ? 65 : 47), right = width - 23;
  const horizontal = axes.find(axis => axis.position === 'bottom' || axis.position === 'top');
  const vertical = axes.find(axis => axis.position === 'left' || axis.position === 'right');
  const points = series.map(item => item.values.flatMap((value, index) => {
    const input = item.coordinates[index];
    if (typeof input !== 'number' && (typeof input !== 'string' || !input.trim())) return [];
    const x = Number(input);
    if ((horizontal?.logarithmicBase && x <= 0) || (vertical?.logarithmicBase && value <= 0)) return [];
    return Number.isFinite(x) ? [{ x, y:value,index }] : [];
  }));
  const coordinates = points.flat();
  if (!coordinates.length) return [];
  const bounds = (key: 'x' | 'y') => {
    const values = coordinates.map(item => item[key]);
    const min = Math.min(...values);
    return { min, span: Math.max(...values) - min || 1 };
  };
  const x = bounds('x'), y = bounds('y');
  const xScale = sheetChartScale(horizontal, coordinates.map(p=>p.x), left, right, x.min, x.min + x.span);
  const yScale = sheetChartScale(vertical, coordinates.map(p=>p.y), bottom, top, y.min, y.min + y.span);
  const projectX = xScale?.number ?? ((value: number) => left + (value - x.min) / x.span * (right - left));
  const projectY = yScale?.number ?? ((value: number) => bottom - (value - y.min) / y.span * (bottom - top));
  hits?.push({kind:'plot',box:[left,top,right-left,bottom-top]},
    {kind:'axis',box:[0,top,left,bottom-top],label:'value'},
    {kind:'axis',box:[left,bottom,right-left,27],label:'category'});
  context.font = '12px sans-serif';
  for (let tick = 0; tick < 5; tick++) {
    const xValue = xScale?.tick(tick / 4) ?? x.min + x.span * tick / 4;
    const yValue = yScale?.tick(tick / 4) ?? y.min + y.span * tick / 4;
    plotGridLine(context, projectX(xValue), top, projectX(xValue), bottom);
    plotGridLine(context, left, projectY(yValue), right, projectY(yValue));
    context.fillStyle = '#5a6878';
    context.textAlign = 'center';
    context.fillText(String(Number(xValue.toPrecision(3))), projectX(xValue), bottom + 16);
    context.textAlign = 'right';
    context.fillText(String(Number(yValue.toPrecision(3))), left - 5, projectY(yValue) + 4);
  }
  for (const [index, item] of points.entries()) {
    context.fillStyle = series[index]?.fillColor||itemAt(palette, index % palette.length);
    if(style!=='marker'&&item.length){
      context.strokeStyle=series[index]?.lineColor||context.fillStyle;
      context.lineWidth=2.25;context.beginPath();context.moveTo(projectX(itemAt(item, 0).x),projectY(itemAt(item, 0).y));
      for(let j=1;j<item.length;j++){
        const p=itemAt(item, j),a=itemAt(item, j-1),m=projectX((a.x+p.x)/2);
        if(style.startsWith('smooth'))context.bezierCurveTo(m,projectY(a.y),m,projectY(p.y),projectX(p.x),projectY(p.y));
        else context.lineTo(projectX(p.x),projectY(p.y));
      }
      context.stroke();
    }
    for (const point of item) {
      const x=projectX(point.x),y=projectY(point.y);
      context.beginPath();
      if(style==='marker'||style.endsWith('Marker'))context.arc(x,y,4.5,0,Math.PI*2);
      context.fill();
      chartPoint(hits,itemAt(series, index).index,point.index,itemAt(series, index).labels[point.index],x-6,y-6,12,12);
    }
  }
  return series.flatMap(item => {
    const number = (index: number) => Number(item.coordinates[index]);
    return paintLinearTrendline(context, item, number, index => projectX(number(index)), projectY);
  });
}

function plotGridLine(context: CanvasRenderingContext2D, x: number, y: number, endX: number, endY: number,color='') {
  context.strokeStyle = color||'#dbe2eb';
  context.beginPath();
  context.moveTo(x, y);
  context.lineTo(endX, endY);
  context.stroke();
}
