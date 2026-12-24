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
import { itemAt } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';

type Point={x:number;y:number};
type Samples={values:number[];missing:Set<number>};

export function seriesErrors({values,missing}:Samples,errors:Fields[]) {
  const vertical=errors.filter(e=>e.direction==='y'&&['fixedVal','stdErr','stdDev','percentage'].includes(String(e.type)));
  if(!vertical.length)return [];
  let count=0,mean=0,sum=0;
  values.forEach((y,i)=>{
    if(missing.has(i)||!Number.isFinite(y))return;
    const d=y-mean;
    mean+=d/++count;
    sum+=d*(y-mean);
  });
  const dev=count>1?Math.sqrt(Math.max(0,sum/(count-1))):0;
  return values.flatMap((value,index)=>missing.has(index)?[]:vertical.flatMap(e=>{
    const amount=Number(e.amount??1);
    const spread=e.type==='percentage'?Math.abs(value)*amount/100:e.type==='stdErr'?dev/Math.sqrt(count):
      e.type==='stdDev'?dev*amount:amount;
    if(!Number.isFinite(spread)||spread<=0)return [];
    // A standard-deviation bar is centred on the series mean.
    const centre=e.type==='stdDev'?mean:value;
    return [{index,low:centre-(e.sign==='plus'?0:spread),high:centre+(e.sign==='minus'?0:spread),caps:e.endCaps!==false}];
  }));
}

export function trendCurve(data:Samples,settings:Fields,number:(index:number)=>number):{points:Point[];equation?:string} {
  const points=data.values.flatMap((y,index)=>{
    const x=number(index);
    return !data.missing.has(index)&&Number.isFinite(x)&&Number.isFinite(y)?[{x,y}]:[];
  });
  if(points.length<2)return {points:[]};
  const result:Point[]=[];
  if(settings.type==='movingAvg'){
    const period=Number(settings.period??2);
    if(!Number.isInteger(period)||period<2||period>points.length)return {points:[]};
    let sum=0;
    points.forEach(({x,y},i)=>{
      sum+=y;
      if(i>=period)sum-=itemAt(points, i-period).y;
      if(i+1>=period)result.push({x,y:sum/period});
    });
    return {points:result};
  }
  const exp=settings.type==='exp';
  if(!exp&&settings.type!=='linear'||exp&&points.some(p=>p.y<=0))return {points:[]};
  // Regress log(y) on x for an exponential fit. Hold the requested intercept
  // fixed when it is specified on an imported trendline.
  let meanX=0,meanY=0,xy=0,xx=0,start=Infinity,end=-Infinity;
  const fixed=typeof settings.intercept==='number'?settings.intercept:undefined;
  if(exp&&fixed!==undefined&&fixed<=0)return {points:[]};
  if(fixed!==undefined)meanY=exp?Math.log(fixed):fixed;
  points.forEach(({x,y},i)=>{
    start=Math.min(start,x);end=Math.max(end,x);
    const value=exp?Math.log(y):y;
    const dx=x-meanX;
    if(fixed===undefined){
      meanX+=dx/(i+1);
      meanY+=(value-meanY)/(i+1);
    }
    xy+=dx*(value-meanY);
    xx+=dx*(x-meanX);
  });
  if(!xx)return {points:[]};
  const slope=xy/xx;
  start-=Number(settings.backward??0);end+=Number(settings.forward??0);
  const steps=exp?72:1;
  for(let j=0;j<=steps;j++){
    const x=start+(end-start)*j/steps;
    const fit=meanY+slope*(x-meanX),y=exp?Math.exp(fit):fit;
    if(Number.isFinite(x)&&Number.isFinite(y))result.push({x,y});
  }
  // Use the fit that produced the forecast. Extrapolated points and gaps
  // must not participate in a second regression for the equation label.
  if(settings.displayEquation===true && result.length>=2){
    if(typeof settings.equationLabel==='string' && settings.equationLabel)
      return {points:result,equation:settings.equationLabel};
    if(!exp){
      const intercept=meanY-slope*meanX;
      const format=(n:number)=>Number(Math.abs(n)<1e-9?0:n.toPrecision(5));
      const equation='y = '+format(slope)+'x'+(intercept < -1e-9?' − ':' + ')+format(Math.abs(intercept));
      return {points:result,equation};
    }
  }
  return {points:result};
}

export function trendSamples(data:Samples,settings:Fields,number:(index:number)=>number){
  return trendCurve(data,settings,number).points;
}

export function plotCurve(ctx:CanvasRenderingContext2D,points:Point[],smooth=false) {
  if(!points.length)return;
  ctx.beginPath();ctx.moveTo(itemAt(points, 0).x,itemAt(points, 0).y);
  for(let i=1;i<points.length;i++){
    const b=itemAt(points, i-1),c=itemAt(points, i);
    if(!smooth){ctx.lineTo(c.x,c.y);continue}
    const a=points[i-2]??b,d=points[i+1]??c;
    ctx.bezierCurveTo(b.x+(c.x-a.x)/6,b.y+(c.y-a.y)/6,c.x-(d.x-b.x)/6,c.y-(d.y-b.y)/6,c.x,c.y);
  }
  ctx.stroke();
}
