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
import { isList, itemAt, object } from '@mokrew/contracts/field-values';
import { samplePdfModelTimeline } from './pdfModelTimeline.js';
import type { PdfModelAnimation } from './pdfModelTimeline.js';

type Fields = Record<string, unknown>;
type Accessor = {count:number; read:(row:number,axis?:number)=>number};
type Property = 'translation'|'rotation'|'scale';
type Sampler = { times:number[]; values:Accessor; components:number; property:Property; interpolation:string };

const array=(value:unknown):unknown[]=>isList(value)?value:[];
const index=(value:unknown)=>typeof value==='number' && Number.isSafeInteger(value) && value>=0?value:-1;

function quaternion(values:number[]):number[] {
  const length=Math.hypot(...values);
  return length>1e-12 ? values.map(value=>value/length) : [0,0,0,1];
}

function slerp(from:number[],to:number[],amount:number):number[] {
  const start=quaternion(from), end=quaternion(to);
  const dot=start.reduce((sum,value,axis)=>sum+value*itemAt(end, axis),0);
  const sign=dot<0?-1:1;
  const cosine=Math.min(1,Math.abs(dot));
  if (cosine>.9995) return quaternion(start.map((value,axis)=>value+(sign*itemAt(end, axis)-value)*amount));
  const angle=Math.acos(cosine), sine=Math.sin(angle);
  return start.map((value,axis)=>(value*Math.sin(angle*(1-amount))+sign*itemAt(end, axis)*Math.sin(angle*amount))/sine);
}

function sample(channel:Sampler,time:number) {
  const {times,values,components,property,interpolation}=channel;
  const cubic=interpolation==='CUBICSPLINE';
  const tuple=(row:number)=>Array.from({length:components},(_,axis)=>values.read(row,axis));
  const key=(row:number)=>tuple(cubic?row*3+1:row);
  const finish=(value:number[])=>property==='rotation'?quaternion(value):value;
  let before=0, after=times.length-1;
  if (time<=itemAt(times, before)) return finish(key(before));
  if (time>=itemAt(times, after)) return finish(key(after));
  while (after-before>1) {
    const middle=Math.floor((before+after)/2);
    if (itemAt(times, middle)<=time) before=middle;
    else after=middle;
  }
  const from=key(before);
  if (interpolation==='STEP') return finish(from);
  const to=key(after);
  const interval=itemAt(times, after)-itemAt(times, before);
  const t=(time-itemAt(times, before))/interval;
  if (!cubic) return property==='rotation'?slerp(from,to,t):from.map((value,axis)=>value+(itemAt(to, axis)-value)*t);
  const outgoing=tuple(before*3+2), incoming=tuple(after*3);
  const t2=t*t, t3=t2*t;
  return finish(from.map((value,axis)=>(2*t3-3*t2+1)*value+(t3-2*t2+t)*interval*itemAt(outgoing, axis)
    +(-2*t3+3*t2)*itemAt(to, axis)+(t3-t2)*interval*itemAt(incoming, axis)));
}

export function samplePdfGltfAnimation(gltf:Fields,animation:PdfModelAnimation,elapsed:number,
  access:(value:unknown,kind:'scalar'|'vec3'|'vec4')=>Accessor|undefined) {
  const declared=object(array(gltf.animations)[animation.index]);
  const samplers=array(declared.samplers);
  const nodes=array(gltf.nodes);
  const channels=array(declared.channels);
  if (channels.length>256) return undefined;
  const targets=new Map<number,Map<Property,Sampler>>();
  let end=0, first=Infinity, remainingSamples=90_000;
  for (const value of channels) {
    const channel=object(value);
    const target=object(channel.target);
    const property=target.path;
    const node=index(target.node);
    if ((property!=='translation' && property!=='rotation' && property!=='scale') || node<0 || node>=nodes.length
      || object(nodes[node]).matrix!==undefined || object(nodes[node]).skin!==undefined) continue;
    const sampler=object(samplers[index(channel.sampler)]);
    const interpolation=sampler.interpolation ?? 'LINEAR';
    if (interpolation!=='LINEAR' && interpolation!=='STEP' && interpolation!=='CUBICSPLINE') continue;
    const components=property==='rotation'?4:3;
    const input=access(sampler.input,'scalar'), output=access(sampler.output,components===4?'vec4':'vec3');
    if (!input || !output || output.count!==input.count*(interpolation==='CUBICSPLINE'?3:1)
      || (interpolation==='CUBICSPLINE' && input.count<2)) continue;
    remainingSamples-=output.count;
    if (remainingSamples<0) return undefined;
    const times=Array.from({length:input.count},(_,row)=>input.read(row));
    if (itemAt(times, 0)<0 || times.some((time,i)=>!Number.isFinite(time) || (i>0 && time<=itemAt(times, i-1)))) continue;
    const prior=targets.get(node) ?? new Map<Property,Sampler>();
    if (prior.has(property)) return undefined;
    prior.set(property,{times,values:output,components,property,interpolation});
    targets.set(node,prior);
    first=Math.min(first,itemAt(times, 0));
    end=Math.max(end,itemAt(times, times.length-1));
  }
  if (!targets.size) return undefined;
  const frame=samplePdfModelTimeline(animation,elapsed,first,end);
  if (!frame) return undefined;
  const transforms=new Map<number,Fields>();
  for (const [node,channels] of targets) {
    const overrides:Fields={};
    for (const [property,channel] of channels) {
      const values=sample(channel,frame.modelTime);
      if (values.every(Number.isFinite)) overrides[property]=values;
    }
    transforms.set(node,overrides);
  }
  return {transforms,frame};
}
