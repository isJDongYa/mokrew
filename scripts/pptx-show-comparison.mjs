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
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { basename, join } from 'node:path';
import { createCanvas, loadImage } from '@napi-rs/canvas';

// Match normalized observations in script order. Never infer a vendor run
// from a hand-edited copy of a Mokrew trace or from matching thumbnails.
const sha = bytes=>createHash('sha256').update(bytes).digest('hex');
const cache = new Map();
async function pixels(dir,frame) {
  if (!frame.frame || basename(frame.frame)!==frame.frame || !/\.png$/iu.test(frame.frame)) throw new Error('Expected a local keyframe PNG');
  const file = readFileSync(join(dir,frame.frame));
  if (sha(file)!==frame.image) throw new Error('Keyframe digest mismatch');
  if (cache.has(frame.image)) return cache.get(frame.image);
  const image = await loadImage(file);
  const ctx = createCanvas(320,180).getContext('2d');
  ctx.drawImage(image,0,0,320,180);
  const raw = ctx.getImageData(0,0,320,180).data;
  cache.set(frame.image,raw);
  return raw;
}
export async function comparePlayback(local,vendor,app,base,reference) {
  if (!['External','PowerPoint'].includes(app) || vendor.application!==app || !vendor.version ||
      vendor.version===local.version || !vendor.observer || !Array.isArray(vendor.cases))
    throw new Error('Missing independent playback application, version or observer');
  const differences=[], images=[], unmeasured=[];
  const issue=(key,index,field,expected,observed)=>differences.push({key,index,field,expected,observed});
  if(vendor.cases.length!==local.cases.length)issue('script',null,'caseCount',local.cases.length,vendor.cases.length);
  for (const [i,item] of local.cases.entries()) {
    const sample=vendor.cases[i];
    if (!sample || sample.sha256!==item.sha256 || sample.key!==item.key)
      throw new Error('Wrong playback input or order for '+item.key);
    if (!Array.isArray(sample.events) || sample.events.length!==item.events.length) {
      issue(item.key,null,'events',item.events.length,sample.events?.length);
      continue;
    }
    const tracks=rows=>rows?.map(t=>[t.kind,t.id,t.resource]);
    if(JSON.stringify(tracks(sample.media))!==JSON.stringify(tracks(item.media)))
      issue(item.key,null,'media',tracks(item.media),tracks(sample.media));
    for(const [index,event] of item.events.entries()){
      const actual=sample.events[index];
      for(const field of ['action','target','slideId','click','trigger','ms']) {
        if(event[field]!==actual[field])issue(item.key,index,field,event[field],actual[field]);
      }
      let uncertain=false;
      if (actual.interval!==undefined) {
        const span=actual.interval;
        if(!Array.isArray(span)||span.length!==2||!span.every(Number.isFinite)||span[0]<0||span[1]<span[0])
          throw new Error('Invalid External sampling interval');
        uncertain=event.ms!==undefined && Math.max(Math.abs(event.ms-span[0]),Math.abs(event.ms-span[1]))>34;
        if(uncertain)
          unmeasured.push({key:item.key,index,field:'clock',requested:event.ms,interval:span});
      }
      for(const [field,tolerance] of Object.entries({opacity:.05,x:.005,y:.005,start:34,end:34,actual:34})) {
        const expected=event[field], value=actual[field];
        // Preserve the measured blend, but do not report a playback defect
        // merely because a screen capture straddled the requested frame.
        if(uncertain && field==='opacity' && Number.isFinite(value))continue;
        if(expected!==undefined && !Number.isFinite(value) && sample.recording){
          unmeasured.push({key:item.key,index,field,requested:expected});
        } else if(expected!==undefined && (!Number.isFinite(value)||Math.abs(expected-value)>tolerance))
          issue(item.key,index,field,expected,value);
      }
      if(!event.frame)continue;
      const a=await pixels(base,event), b=await pixels(reference,actual);
      let changed=0;
      for(let j=0;j<a.length;j+=4)if(Math.max(Math.abs(a[j]-b[j]),Math.abs(a[j+1]-b[j+1]),Math.abs(a[j+2]-b[j+2]))>=16)changed++;
      images.push({key:item.key,index,changed,total:a.length/4,local:event.frame,observed:actual.frame});
    }
  }
  const identical=images.length && images.every(r=>!r.changed);
  return {application:app,version:vendor.version,observer:vendor.observer,
    status:differences.length?'different':unmeasured.length?'inconclusive':'requires-frame-review',
    differences,unmeasured,images,allPixelsIdentical:!!identical};
}
