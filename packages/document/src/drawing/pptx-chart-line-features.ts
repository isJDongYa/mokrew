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
import type { ChartCanvas } from './slide-chart-scene.js';
import { itemAt, numeric, object, records, type Fields } from '@mokrew/contracts/field-values';

type Series = { index:number; values:number[]; missing?:Set<number> };
type Datum = { x:number; y:number };
type Segment = { from:Datum; to:Datum };
type Trend = { points:Datum[]; formula?:string };

function errorSegments(points:Datum[], settings:Fields):Segment[] {
  if (!settings.type || !points.length) return [];
  const mean = points.reduce((sum,p)=>sum+p.y,0)/points.length;
  const sd = Math.sqrt(points.reduce((sum,p)=>sum+(p.y-mean)**2,0)/Math.max(1,points.length-1));
  const amount = numeric(settings.value);
  return points.map(({x,y})=>{
    const deviation = settings.type==='percentage' ? Math.abs(y)*amount/100 : settings.type==='fixedVal' ? amount
      : settings.type==='stdDev' ? sd*amount : sd/Math.sqrt(points.length);
    return {from:{x,y:settings.direction==='plus'?y:y-deviation},to:{x,y:settings.direction==='minus'?y:y+deviation}};
  });
}

function fitTrend(data:Datum[], trend:Fields):Trend {
  if (!trend.type || data.length<2) return {points:[]};
  const points:Datum[]=[];
  if (trend.type==='movingAvg') {
    const length=numeric(trend.period);
    if (!Number.isInteger(length) || length<2 || length>data.length) return {points};
    let sum=0;
    for (const [i,point] of data.entries()) {
      sum+=point.y;
      if (i>=length) sum-=itemAt(data, i-length).y;
      if (i+1>=length) points.push({x:point.x,y:sum/length});
    }
    return {points};
  }
  const exp=trend.type==='exp';
  if (exp && data.some(p=>p.y<=0)) return {points};
  const y=(point:Datum)=>exp ? Math.log(point.y) : point.y;
  const meanX=data.reduce((sum,p)=>sum+p.x+1,0)/data.length;
  const meanY=data.reduce((sum,p)=>sum+y(p),0)/data.length;
  const slope=data.reduce((sum,p)=>sum+(p.x+1-meanX)*(y(p)-meanY),0) /
    data.reduce((sum,p)=>sum+(p.x+1-meanX)**2,0);
  const intercept=meanY-slope*meanX;
  const start=itemAt(data, 0).x, end=itemAt(data, data.length - 1).x+Math.max(0,Math.min(100,numeric(trend.forward)));
  const count=exp?80:1;
  for (let n=0;n<=count;n++) {
    const x=start+(end-start)*n/count;
    const result=intercept+slope*(x+1);
    const value=exp?Math.exp(result):result;
    if (Number.isFinite(value)) points.push({x,y:value});
  }
  const show=(n:number)=>String(Number(n.toPrecision(5)));
  const formula = exp?'y = '+show(Math.exp(intercept))+' e^('+show(slope)+'x)'
    :'y = '+show(slope)+'x '+(intercept<0?'−':'+')+' '+show(Math.abs(intercept));
  return {points,formula:trend.equation?formula:undefined};
}

export function chartStatistics(series:Series[], appearance:Fields) {
  const styles=records(appearance.series);
  let forward=0;
  const range:number[]=[];
  const sets=series.map(item=>{
    const style=styles.find(entry=>entry.index===item.index);
    if (!style?.trend && !style?.errors) return;
    const points=item.values.flatMap((y,x)=>item.missing?.has(x)?[]:[{x,y}]);
    const errors=errorSegments(points,object(style.errors));
    const trend=fitTrend(points,object(style.trend));
    forward=Math.max(forward,(trend.points.at(-1)?.x??-1)+1-item.values.length);
    for (const error of errors) range.push(error.from.y,error.to.y);
    for (const point of trend.points) range.push(point.y);
    return {errors,trend};
  });
  return {sets,range,forward};
}

type Draw = ChartCanvas;
export function chartConnections(context:Draw,series:Series[],appearance:Fields,mapX:(n:number)=>number,
  mapY:(n:number)=>number,step:number,zero:number) {
  const bars=typeof appearance.barGap==='number';
  if (!bars && !appearance.dropLines && !appearance.hiLowLines) return;
  const first=itemAt(series, 0),last=itemAt(series, series.length - 1);
  const w=step/(1+Math.max(0,Math.min(500,numeric(appearance.barGap)))/100);
  context.save();
  context.lineWidth=1;
  context.strokeStyle='#536171';
  const count=Math.max(...series.map(item=>item.values.length));
  for (let i=0;i<count;i++) {
    const values=series.flatMap(row=>i<row.values.length && !row.missing?.has(i)?[itemAt(row.values, i)]:[]);
    if (!values.length) continue;
    const x=mapX(i);
    if (bars && first!==last && !first.missing?.has(i) && !last.missing?.has(i)
      && first.values[i]!==undefined && last.values[i]!==undefined) {
      const a=mapY(itemAt(first.values, i)), b=mapY(itemAt(last.values, i));
      context.fillStyle=b<a?'#dae9f9':'#43526a';
      context.fillRect(x-w/2,a,w,b-a);
      context.strokeRect(x-w/2,a,w,b-a);
    }
    if (appearance.dropLines || (appearance.hiLowLines && values.length>=2)) {
      const lo=mapY(Math.min(...values)),hi=mapY(Math.max(...values));
      context.beginPath();
      context.moveTo(x,appearance.dropLines?Math.min(hi,zero):hi);
      context.lineTo(x,appearance.dropLines?Math.max(lo,zero):lo);
      context.stroke();
    }
  }
  context.restore();
}

export function paintChartStatistics(context:Draw, stats:ReturnType<typeof chartStatistics>,
  mapX:(n:number)=>number, mapY:(n:number)=>number, color:(i:number)=>string,
  columnWidth:number,left:number,top:number) {
  context.save();
  context.lineWidth=1.25;
  context.textAlign='left';
  context.font='11px sans-serif';
  let row=0;
  for (const [i,set] of stats.sets.entries()) {
    if (!set) continue;
    const {errors,trend}=set;
    context.strokeStyle='#26343b';
    context.beginPath();
    const offset=(i-(stats.sets.length-1)/2)*columnWidth;
    for (const {from,to} of errors) {
      const x=mapX(from.x)+offset,y1=mapY(from.y),y2=mapY(to.y);
      context.moveTo(x,y1); context.lineTo(x,y2);
      for (const y of [y1,y2]) { context.moveTo(x-4,y);context.lineTo(x+4,y) }
    }
    context.stroke();
    if (!trend.points.length) continue;
    context.strokeStyle=context.fillStyle=color(i);
    context.setLineDash([6,3]);
    context.beginPath();
    for (const point of trend.points) context.lineTo(mapX(point.x),mapY(point.y));
    context.stroke();
    context.setLineDash([]);
    if (trend.formula) context.fillText(trend.formula,left+6,top+14+row++*14);
  }
  context.restore();
}
