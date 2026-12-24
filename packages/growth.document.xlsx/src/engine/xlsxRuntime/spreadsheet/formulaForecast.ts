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
import { createHash } from 'node:crypto';
import { xlsxSerialToDateTime } from './dateSerial.js';
import { gaussianQuantile } from './distributionMath.js';
import { sumNumbers } from '../ast/accumulator.js';

// Local additive exponential smoothing. Missing observations are interpolated
// only after duplicate timestamps have been collapsed.
export type ForecastInput={dateSystem?:import('./spreadsheetTypes.js').XlsxDateSystem;values:number[];times:number[];target?:number;metric?:number;
  level?:number;period:number;fill:number;aggregation:number;signal?:AbortSignal;cache?:ForecastCache;report?:Record<string,string|number>};
type Fit={level:number;trend:number;season:number[];errors:number[];loss:number;alpha:number;beta:number;gamma:number};
type ForecastEntry={grid:number[];requested:number;period:number;result?:Fit;digest?:string};
type ForecastCache={entry?:ForecastEntry;fits?:number};

function aggregate(group:number[],mode:number){
  switch(mode){
    case 0:case 1:return sumNumbers(group)/group.length;
    case 2:case 3:return group.length;
    case 4:return Math.max(...group);
    case 5:{
      group.sort((a,b)=>a-b);
      const i=group.length>>1;
      return group.length%2?itemAt(group, i):(itemAt(group, i-1)+itemAt(group, i))/2;
    }
    case 6:return Math.min(...group);
    default:return sumNumbers(group);
  }
}
function detect(values:number[],signal?:AbortSignal){
  // Compare first differences to avoid identifying a linear trend as a season.
  const diff=values.slice(1).map((v,i)=>v-itemAt(values, i));
  const mean=sumNumbers(diff)/diff.length;
  const residual=diff.map(x=>x-mean);
  let period=0, score=0.6;
  const scores:number[]=[];
  for(let lag=2;lag<=Math.min(8760,values.length/2,5_000_000/values.length);lag++){
    signal?.throwIfAborted();
    let product=0,left=0,right=0;
    for(let i=lag;i<residual.length;i++){
      const x=itemAt(residual, i), y=itemAt(residual, i-lag);
      product+=x*y;left+=x*x;right+=y*y;
    }
    const corr=product/Math.sqrt(left*right);
    scores[lag]=corr;
    if(corr>score+1e-8){score=corr;period=lag;}
  }
  // A multiple of the fundamental period uses fewer observations. For
  // noisy, strongly seasonal data prefer a divisor within one percentage
  // point of the best correlation. Preserve an exact longer repetition.
  if(score<1-1e-8){
    for(let k=2;k<=period/2;k++)if(period%k===0 && itemAt(scores, k)>=0.98 && itemAt(scores, k)>=score-0.01)return k;
  }
  return period;
}
function fit(values:number[],period:number,signal?:AbortSignal) {
  const n=values.length;
  const initial=period?sumNumbers(values.slice(0,period))/period:itemAt(values, 0);
  const trend=period? (sumNumbers(values.slice(period,2*period))/period-initial)/period : itemAt(values, 1)-initial;
  const base=initial-(period?trend*(period-1)/2:0);
  const initialSeason=values.slice(0,period).map((v,i)=>v-base-i*trend);
  function run(alpha:number,beta:number,gamma:number):Fit{
    const season=initialSeason.slice();
    const errors:number[]=[];
    let level=base, slope=trend,loss=0;
    for(let i=1;i<n;i++){
      if((i&2047)===0)signal?.throwIfAborted();
      const k=period?i%period:0;
      const last=season[k]??0;
      const predicted=level+slope+last;
      const residual=itemAt(values, i)-predicted;
      const next=predicted-last+alpha*residual;
      slope+=beta*(next-level-slope);
      level=next;
      if(period)season[k]=last+gamma*(itemAt(values, i)-level-last);
      errors.push(residual);
      loss+=residual*residual;
    }
    return {level,trend:slope,season,errors,loss,alpha,beta,gamma};
  }
  let best=run(0.5,0.25,period?0.25:0);
  // Bounded coordinate search. Reproducible even when all fits are exact.
  for(let step=0.25;step>=1/1024&&best.loss>0;step/=2){
    for(let k=0;k<(period?3:2);k++)for(const direction of [-1,1]){
      const p:[number,number,number]=[best.alpha,best.beta,best.gamma];
      p[k]=Math.min(1,Math.max(0,itemAt(p, k)+step*direction));
      const next=run(...p);
      if(next.loss<best.loss)best=next;
    }
  }
  return best;
}
// Calendar axes cannot be inferred from a constant number of days. Only
// normalize strictly monthly, quarterly or annual observations anchored
// either to the same day of month or consistently to the last day.
function calendarAxis(ordered:number[],target:number|undefined,dateSystem:import('./spreadsheetTypes.js').XlsxDateSystem){
  if(ordered.length<3||itemAt(ordered, 1)-itemAt(ordered, 0)<28||!ordered.every(Number.isInteger))return;
  const month=(t:number)=>{
    const d=xlsxSerialToDateTime(t,dateSystem);
    if(d.kind==='timeOnly'||!d.year||!d.month||!d.day)throw new RangeError('Invalid month');
    const leap=d.year===1900&&dateSystem==='1900'||(d.year%4===0&&d.year%100!==0||d.year%400===0);
    const last=[31,leap?29:28,31,30,31,30,31,31,30,31,30,31][d.month-1];
    return {index:d.year*12+d.month,day:d.day,end:d.day===last};
  };
  try{
    const points=ordered.map(month);
    const end=points.every(p=>p.end);
    if(!end&&!points.every(p=>p.day===itemAt(points, 0).day))return;
    const indexes=points.map(p=>p.index);
    if(!indexes.some((x,i)=>i>0&&[1,3,12].includes(x-itemAt(indexes, i-1))))return;
    if(target===undefined)return {indexes};
    if(!Number.isInteger(target))return;
    const goal=month(target);
    if(end?!goal.end:goal.day!==itemAt(points, 0).day)return;
    return {indexes,target:goal.index};
  }catch{return;}
}

export function forecastSeries(input:ForecastInput):number|string {
  const {times,values,fill,aggregation,signal,report}=input;
  if(report)Object.assign(report,{observations:values.length,requestedPeriod:input.period,aggregation,
    fill:fill===1?'linear':'zero',...(input.level!==undefined?{confidence:input.level}:{})});
  signal?.throwIfAborted();
  if(times.length!==values.length)return '#N/A';
  if(times.length<2||times.length>100000||![0,1].includes(fill)||!Number.isInteger(aggregation)||
      aggregation<0||aggregation>7||!Number.isInteger(input.period)||input.period<0||input.period>8760)return '#NUM!';
  const groups=new Map<number,number[]>();
  times.forEach((t,i)=>{
    if((i&1023)===0)signal?.throwIfAborted();
    const list=groups.get(t)??[];
    list.push(itemAt(values, i));
    groups.set(t,list);
  });
  const ordered=[...groups.keys()].sort((a,b)=>a-b);
  if(ordered.length<2)return '#NUM!';
  const calendar=input.dateSystem&&calendarAxis(ordered,input.target,input.dateSystem);
  const axis=calendar?.indexes??ordered;
  let step=Infinity;
  for(let i=1;i<ordered.length;i++)step=Math.min(step,itemAt(axis, i)-itemAt(axis, i-1));
  const length=Math.round((itemAt(axis,axis.length-1)-itemAt(axis, 0))/step)+1;
  if(!Number.isFinite(length)||length>100000||ordered.length<length*0.7)return '#NUM!';
  const grid:number[]=[],interpolated:string[]=[];
  if(report)Object.assign(report,{start:axis[0],step,stepUnit:calendar?'month':'timeline',points:length,
    duplicates:times.length-ordered.length,missing:length-ordered.length});
  for(const [index,t] of ordered.entries()){
    if((grid.length&1023)===0)signal?.throwIfAborted();
    const slot=(itemAt(axis, index)-itemAt(axis, 0))/step, at=Math.round(slot);
    if(Math.abs(slot-at)>1e-6)return '#NUM!';
    const group=groups.get(t);
    if(!group)return '#NUM!';
    const end=aggregate(group,aggregation), last=grid.at(-1)??end;
    const start=grid.length-1;
    while(grid.length<at){
      const v=fill?last+(end-last)*(grid.length-start)/(at-start):0;
      if(report&&interpolated.length<16)interpolated.push((grid.length+1)+'='+v);
      grid.push(v);
    }
    grid.push(end);
  }
  // One entry per calculation pass. Its key is the normalized measurements,
  // not a cell address, so iterative updates cannot reuse an obsolete fit.
  const cache=input.cache;
  const last=cache?.entry;
  const same=last && last.requested===input.period && last.grid.length===grid.length &&
    last.grid.every((v,i)=>Object.is(v,grid[i]));
  const period=same?last.period:input.period===1?detect(grid,signal):input.period;
  if(period*2>length)return '#NUM!';
  const entry:ForecastEntry=same?last:{grid,requested:input.period,period};
  if(cache)cache.entry=entry;
  if(report){
    // Hash the bounded, regularly spaced training series only once per fit.
    // Metric, target and confidence are queries against the same model.
    entry.digest??=createHash('sha256').update(JSON.stringify(grid)).digest('hex');
    const fitId=createHash('sha256').update(JSON.stringify(['additive-ETS-v2',entry.digest,axis[0],step,
      report.stepUnit,period])).digest('hex');
    Object.assign(report,{period,fitId,interpolated:interpolated.join(','),omitted:Math.max(0,length-ordered.length-interpolated.length)});
    if(input.metric!==undefined)Object.assign(report,{metric:input.metric,
      statistic:['period','alpha','beta','gamma','MASE','sMAPE','MAE','RMSE','step'][input.metric],
      unit:['steps','ratio','ratio','ratio','ratio','ratio','value','value',report.stepUnit][input.metric]});
  }
  if(input.metric===0)return period;
  if(input.metric===8)return step;
  if(!entry.result) {
    entry.result=fit(grid,period,signal);
    if(cache)cache.fits=(cache.fits??0)+1;
  }
  const result=entry.result;
  const {errors,loss,alpha,beta,gamma,level,trend,season}=result;
  const rmse=Math.sqrt(loss/errors.length);
  if(report)Object.assign(report,{alpha,beta,gamma,residuals:errors.length,sse:loss,rmse});
  if(input.metric!==undefined){
    const mae=sumNumbers(errors.map(Math.abs))/errors.length;
    const scale=sumNumbers(grid.slice(1).map((x,i)=>Math.abs(x-itemAt(grid, i))))/errors.length;
    const smape=sumNumbers(errors.map((e,i)=>{
      const y=itemAt(grid, i+1), d=Math.abs(y)+Math.abs(y-e);
      return d?2*Math.abs(e)/d:0;
    }))/errors.length;
    return [0,alpha,beta,gamma,scale?mae/scale:0,smape,mae,rmse][input.metric]??'#NUM!';
  }
  const target=calendar?.target??input.target;
  if(target===undefined)return '#NUM!';
  const h=(target-itemAt(axis,axis.length-1))/step;
  if(report)report.horizon=h;
  if(!(h>=0))return '#NUM!';
  if(input.level!==undefined){
    if(!(input.level>0&&input.level<1))return '#NUM!';
    const future=Math.max(0,h-1);
    const variance=1+alpha**2*future*(1+beta*(future+1)+beta**2*(future+1)*(2*future+1)/6);
    if(report)report.varianceMultiplier=variance;
    return gaussianQuantile((1+input.level)/2)*rmse*Math.sqrt(variance);
  }
  const value=(d:number)=>level+trend*d+(period?itemAt(season, (length-1+d)%period):0);
  const whole=Math.floor(h);
  return value(whole)+(h-whole)*(value(whole+1)-value(whole));
}
