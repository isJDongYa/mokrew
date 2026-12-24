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
import { installed, treeLock } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { canvas } from './support/raster.mjs';
import * as fs from 'node:fs';
import * as processes from 'node:child_process';
import { join } from 'node:path';
const {create} = await installed('growth.document.pdf/dist/format.js');
const {renderPdfPageToCanvas} = await installed('document/dist/canvas/pdfCanvasDevice.js');
import { read, out, sample, sha, save } from './support/runtime.mjs';

const name='arch07-input-62a98455f55e.pdf';
const original=sample(name);
const expected='62a98455f55e79199cf46e3dcfd1906f1f9946b9ad0052629b769db9853b6749';
assert.equal(sha(original),expected);
const driver=create({context:async()=>canvas},fs,processes);
const target={product:'standard',version:'1',purpose:'display',language:'zh-CN',platform:'macos',fonts:'local'};
const report={name,original:expected,build:sha(fs.readFileSync(treeLock)),areas:[],seams:[]};
const browserRuntime={window:{Image:canvas.Image,DOMMatrix:canvas.DOMMatrix,DOMException},document:{createElement:()=>canvas.createCanvas(1,1)}};

async function open(id,bytes=original){
  await driver.open({id,name,path:join(out,id+'.pdf'),bytes,history:[],cursor:0,cleanCursor:0});
  return driver.get(id).native;
}
function point([a,b,c,d,e,f],[x,y]){return [a*x+c*y+e,b*x+d*y+f]}
const deliver=(id,tile,scale=1)=>driver.project(id,{view:'pdf-display-tile',target,page:1,tile,scale});
async function decode(bytes){
  const img=await canvas.loadImage(Buffer.from(bytes));
  const ctx=canvas.createCanvas(img.width,img.height).getContext('2d');
  ctx.drawImage(img,0,0);
  return ctx.getImageData(0,0,img.width,img.height).data;
}
function write(name,bytes){fs.writeFileSync(join(out,name),bytes);return {name,sha:sha(bytes)}}
async function display(id,ast){
  const preview=await driver.project(id,{view:'workbench',page:1,pageLimit:1});
  assert.deepEqual(preview.astRevision,{documentId:ast.documentId,revision:ast.revision});
  return preview;
}

// Independent continuous reference. Clip the triangle against each pixel square,
// then integrate its area by oriented edge products in cell-local coordinates.
function coverage(triangle,x,y){
  let poly=triangle.map(([a,b])=>[a-x,b-y]);
  for(const [axis,v,sign] of [[0,0,1],[0,1,-1],[1,0,1],[1,1,-1]]){
    if(!poly.length)return 0;
    const next=[];
    for(let i=0;i<poly.length;i++){
      const a=poly[i],b=poly[(i+1)%poly.length],da=(a[axis]-v)*sign,db=(b[axis]-v)*sign;
      if(da>=0)next.push(a);
      if((da>=0)!==(db>=0)){
        const ratio=da/(da-db);
        next.push([a[0]+(b[0]-a[0])*ratio,a[1]+(b[1]-a[1])*ratio]);
      }
    }
    poly=next;
  }
  const area=Math.abs(poly.reduce((sum,[a,b],i)=>{
    const [c,d]=poly[(i+1)%poly.length];return sum+a*d-b*c;
  },0))/2;
  assert.ok(area>=0&&area<=1+1e-10);
  return area<1e-9?0:area>1-1e-9?1:area;
}
function stats(values){
  const absolute=values.map(Math.abs);
  return {count:values.length,mismatch:absolute.filter(n=>n>0).length,max:Math.max(...absolute),
    mean:absolute.reduce((s,n)=>s+n,0)/values.length,bias:values.reduce((s,n)=>s+n,0)/values.length};
}
async function compare(id,matrix,background){
  const doc=await open(id);
  if(matrix){
    const paths=read(doc.ast(),{scope:'objects',page:1,limit:100}).items.filter(v=>v.type==='path');
    const selected=paths.find(v=>v.rect.join()==='70,330,180,410');
    const edit={operation:'transformPageObjects',pageNumber:1,members:[{type:'path',target:selected.item.source}],pageTransform:matrix};
    doc.apply(edit);assert.ok(doc.undo());assert.equal(sha(doc.serialize()),expected);assert.ok(doc.redo());
  }
  const root=doc.ast(),snapshot=await display(id,root),state=doc.state();
  const local=canvas.createCanvas(1,1);
  await renderPdfPageToCanvas({canvas:local,page:snapshot.pages[0],renderResources:snapshot.renderResources,scale:1,browserRuntime});
  const ctx=local.getContext('2d');
  const transparent=ctx.getImageData(0,0,600,720).data;
  ctx.setTransform(1,0,0,1,0,0);ctx.globalCompositeOperation='destination-over';
  ctx.fillStyle='rgb('+background.join(',')+')';ctx.fillRect(0,0,600,720);
  const whole=ctx.getImageData(0,0,600,720).data;
  const tile={x:70,y:310,width:110,height:80};
  const points=[[70,330],[180,330],[70,410]].map(p=>matrix?point(matrix,p):p).map(([x,y])=>[x,720-y]);
  const interior=[],edge=[],outside=[],rows=[];
  let integral=0,measured=0;
  for(let y=tile.y;y<tile.y+tile.height;y++){
    for(let x=tile.x;x<tile.x+tile.width;x++){
      const area=coverage(points,x,y);
      const offset=4*(600*y+x);
      const actual=whole.subarray(offset,offset+4);
      const channel=background.map((component,i)=>actual[i]-Math.round((1-area)*component));
      const delta=channel.reduce((r,n)=>Math.abs(n)>Math.abs(r)?n:r,0);
      assert.equal(actual[3],255);
      (area===0?outside:area===1?interior:edge).push(delta);
      integral+=area;measured+=transparent[offset+3]/255;
      rows.push([x,y,area,...actual,delta]);
    }
  }
  const metrics={id,matrix,background,tile,points,interior:stats(interior),outside:stats(outside),edge:stats(edge),
    integral,measured,revision:root.revision,source:write(id+'.png',local.toBuffer('image/png')),
    samples:write(id+'.csv','x,y,coverage,r,g,b,a,maxSignedError\n'+rows.map(v=>v.join(',')).join('\n')+'\n')};
  console.log(id,JSON.stringify({edge:metrics.edge,interior:metrics.interior,outside:metrics.outside,integral,measured}));
  assert.equal(rows.length,8800);
  if(!matrix){
    assert.equal(edge.length,180);assert.ok(Math.abs(integral-4400)<1e-6);
    assert.equal(metrics.interior.max,0);assert.equal(metrics.outside.max,0);
    const delivered=await deliver(id,{x:0,y:0,width:600,height:720});
    assert.equal(delivered.revision,root.revision);write('driver.png',delivered.bytes);
    const check=await decode(delivered.bytes);
    assert.equal(snapshot.pages[0].colorTarget.space,'sRGB');
    assert.equal(sha(check),sha(whole));
    const ops=snapshot.pages[0].renderOps;
    const first=ops.findIndex(v=>v.type==='setFillColor'&&v.color.join()==='1,0,0');
    const last=ops.findIndex(v=>v.type==='setFillColor'&&v.color.join()==='0,0,1');
    assert.ok(first>0&&first<last);
    const alpha=ops.slice(first,last).find(v=>v.type==='setGraphicsAlpha');
    assert.equal(alpha.fillAlpha,.5);
    const sourceOps=read(root,{scope:'content-stream',page:1,objectNumber:7,limit:100}).nodes;
    assert.equal(sourceOps.filter(v=>v.operator==='rg').length,6);
    const colors={input:[ops[first],alpha,ops[last]],space:'DeviceRGB',sourceOps:sourceOps.filter(v=>v.operator==='rg'||v.operator==='gs'),
      blend:'Normal, source over',target:snapshot.pages[0].colorTarget,device:'canvas RGBA8',delivery:'white destination-over, PNG, no display ICC conversion',zones:{}};
    for(const [label,wanted,expectedAlpha,count]of [['red',[255,0,0],255,7650],['overlap',[127,0,128],255,9900],['blue',[127,127,255],128,7000]]){
      const values=new Map(),raw=new Map();let pixels=0;
      for(let x=380;x<555;x++)for(let y=445;y<595;y++){
        const a=x<515&&y>=465,b=x>=425&&y<575;
        if((a&&b?'overlap':a?'red':b?'blue':'')!==label)continue;
        const offset=4*((719-y)*600+x);
        const pixel=[...whole.subarray(offset,offset+4)],src=[...transparent.subarray(offset,offset+4)];
        assert.ok(wanted.every((c,i)=>Math.abs(pixel[i]-c)<=1));assert.equal(pixel[3],255);
        assert.ok(Math.abs(src[3]-expectedAlpha)<=1);
        pixels++;values.set(pixel.join(),1+(values.get(pixel.join())??0));raw.set(src.join(),1+(raw.get(src.join())??0));
      }
      assert.equal(pixels,count);colors.zones[label]={pixels,expected:wanted,raw:[...raw],delivered:[...values]};
    }
    report.colors=colors;
  }else{
    const bytes=doc.serialize();metrics.copy=write(id+'.pdf',bytes);
    const cold=await open(id+'-cold',bytes);
    const verify=await deliver(id+'-cold',{x:0,y:0,width:600,height:720});
    const live=await deliver(id,{x:0,y:0,width:600,height:720});
    assert.equal(sha(verify.bytes),sha(live.bytes));
    assert.equal(read(cold.ast(),{scope:'text',page:1}).items.length,2);await driver.close(id+'-cold');
  }
  assert.equal(doc.ast(),root);assert.deepEqual(doc.state(),state);
  assert.equal(sha(sample(name)),expected);await driver.close(id);
  report.areas.push(metrics);
}
await compare('triangle',null,[255,255,255]);
await compare('reverse',[-1,0,0,1,250,0],[255,255,255]);
await compare('translated',[1,0,0,1,.375,-.25],[255,255,255]);
await compare('tinted',[1,0,0,1,.375,-.25],[230,181,95]);
save('areas',report);
