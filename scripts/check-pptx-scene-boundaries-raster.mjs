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
// Measure a saved native run against the matching signed desktop session.
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdtempSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { unzipSync } from 'fflate';
import { treeLock } from './document-check.mjs';
import { files, sha, space, target } from './check-pptx-scene-boundaries.mjs';
import { decks, session } from './pptx-checks/support/deck.mjs';

assert.ok(process.argv[2], 'Pass the matching sceneBoundaries desktop run directory');
const desktop=resolve(process.argv[2]);
const { read:sample, build, output }=decks('scene-boundaries-raster');
const { createPptxDocumentSession:open }=await session();
const originals=files.map(name=>sha(sample(name)));
const read=path=>JSON.parse(readFileSync(path));
const measure=read(join(desktop,'saved','measurements.json'));
assert.equal(measure.build,readFileSync(join(desktop,'build.sha256'),'utf8').trim());
assert.equal(measure.build,build);
assert.equal(sha(readFileSync(treeLock)),build);
assert.deepEqual(measure.original,originals);
const out=mkdtempSync(join(output,'run-'));
const native=join(out,'native');
const runner=fileURLToPath(new URL('./check-pptx-scene-boundaries.mjs',import.meta.url));
execFileSync(process.execPath,[runner,native],{stdio:'inherit'});
const written=read(join(native,'groups.json'));
const flat=read(join(native,'flat.json'));
for(const [i,row] of [written,flat].entries()) {
  assert.equal(row.build,build);
  assert.equal(row.original,originals[i]);
  assert.equal(row.steps.length,i===0?4:1);
}
const report={build,desktop:measure.build,originals,runs:[],matched:[]};

// Integrate the covered fraction in the unoccluded white gap between the
// boxes. The cross-group connector is outside this short central strip.
function width(ctx,[a,b],half,margin){
  const length=Math.hypot(a.x-b.x,a.y-b.y);
  const ux=(a.x-b.x)/length,uy=(a.y-b.y)/length;
  const mx=(a.x+b.x)/2,my=(a.y+b.y)/2;
  const r=Math.ceil(Math.hypot(half,margin))+1;
  const ox=Math.floor(mx)-r,oy=Math.floor(my)-r,w=2*r+1;
  const {data}=ctx.getImageData(ox,oy,w,w);
  const ink=[149,70,33],background=[255,255,255];
  const dir=ink.map((c,i)=>background[i]-c),square=dir.reduce((s,v)=>s+v*v,0);
  let area=0,baseline=0,paint=0,total=0;
  for(let i=0;i<w*w;i++){
    const x=i%w+ox+.5-mx,y=Math.floor(i/w)+oy+.5-my;
    const within=Math.abs(x*ux+y*uy)<=half&&Math.abs(x*uy-y*ux)<=margin;
    if(!within)continue;
    const rgb=[data[4*i],data[4*i+1],data[4*i+2]];
    const frac=Math.max(0,Math.min(1,dir.reduce((v,c,j)=>v+c*(background[j]-rgb[j]),0)/square));
    const residual=rgb.map((value,j)=>Math.abs(value-background[j]+dir[j]*frac));
    assert.ok(residual.every(n=>n<=3),'unexpected paint inside strip '+rgb);
    total++;area+=frac;baseline+=Number(frac===0);paint+=Number(frac===1);
  }
  assert.ok(baseline&&paint);
  return {center:{x:mx,y:my},half,margin,total,baseline,paint,coverage:area,width:area/(2*half)};
}
for(const step of [0,1,2,3,4]){
  const bytes=step?readFileSync(join(native,'scene-3-'+step+'.pptx')):sample(files[0]);
  assert.equal(sha(bytes),step?written.steps[step-1].output:written.original);
  const doc=open(files[0],bytes);
  try{
    const ast=doc.ast(),slide=ast.presentation.slides[2],view=space(slide);
    const {bytes:image,metadata}=doc.preview({view:'pptx-agent-page',selector:{page:3,width:3840}});
    assert.equal(metadata.sha256,sha(image));
    assert.equal(metadata.width,3840);
    const frame=await loadImage(image);
    assert.deepEqual([frame.width,frame.height],[metadata.width,metadata.height]);
    const ctx=createCanvas(frame.width,frame.height).getContext('2d');
    ctx.drawImage(frame,0,0);
    assert.equal(metadata.failureCount,0);
    const factor=metadata.width/metadata.size.width;
    const coords=view.check('73').positions.map(p=>({x:p.x*factor,y:p.y*factor}));
    const line=view.shape('73').line;
    assert.equal(line.width,4);assert.equal(line.color,'#954621');
    const expected=4*12700*factor*([1,2].includes(step)?target.bounds.height/3023000:1);
    const sample=width(ctx,coords,20,19);
    assert.ok(Math.abs(sample.width-expected)<.2,JSON.stringify({step,sample,expected}));
    writeFileSync(join(out,'frame-'+step+'.png'),image);
    report.runs.push({step,scale:factor,source:sha(bytes),image:sha(image),coords,expected,sample});
  }finally{doc.close()}
}
const turned=measure.lines.find(item=>item.stage==='turned').internal;
const pixels=readFileSync(join(desktop,'screens','desktop-scene-turned.png'));
const image=await loadImage(pixels);
assert.equal(image.width,1660);assert.equal(image.height,1020);
const ctx=createCanvas(image.width,image.height).getContext('2d');
ctx.drawImage(image,0,0);
const screen=width(ctx,turned.ends,8,6);
const nominal=report.runs[1].sample.width/report.runs[1].expected*turned.expectedStroke;
assert.ok(Math.abs(screen.width-nominal)<.2,JSON.stringify({screen,nominal}));
report.screen={sha256:sha(pixels),sample:screen,fromRaster:nominal,expected:turned.expectedStroke,style:turned.stroke};
// ZIP entry timestamps are not drawing content. Compare the complete file
// list and every decompressed payload, including relationship parts.
for(const [file,reference]of [['detached','scene-3-4'],['vertical','scene-1-1']]){
  const saved=readFileSync(join(desktop,'saved',file+'.pptx'));
  assert.equal(sha(saved),measure[file]);
  const title=file==='detached'?files[0]:files[1];
  const parsed=open(title,saved);
  try{assert.equal((await parsed.validateSchema({})).invalidParts,0)}finally{parsed.close()}
  const expected=readFileSync(join(native,reference+'.pptx'));
  assert.equal(sha(expected),(file==='detached'?written:flat).steps.at(-1).output);
  const a=unzipSync(saved),b=unzipSync(expected);
  assert.deepEqual(Object.keys(a).sort(),Object.keys(b).sort());
  for(const name in a)assert.deepEqual(a[name],b[name]);
  report.matched.push({file,sha:sha(saved),count:Object.keys(a).length,invalidParts:0});
}
assert.deepEqual(files.map(name=>sha(sample(name))),originals);
writeFileSync(join(out,'proof.json'),JSON.stringify(report,null,2)+'\n');
console.log('Internal line, CSS pixels',screen.width,'vs',nominal,'from the native page preview');
