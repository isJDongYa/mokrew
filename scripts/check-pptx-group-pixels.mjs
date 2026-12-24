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
// The prepare phase uses local native sessions. The audit phase reads only
// screenshots and save receipts from the existing handoffUiStages driver.
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { sha256 } from './pptx-external-agent-roundtrip.mjs';
import { decks } from './pptx-checks/support/deck.mjs';
import { cases, fixture, prepareGroupScenes } from './pptx-checks/support/group-scenes.mjs';

const [action,directory]=process.argv.slice(2);
if (action==='prepare') await prepareGroupScenes();
else {
  assert.ok(action==='verify' && directory, 'Pass prepare or verify and the six desktop run directories');
  await verify(resolve(directory));
}

async function verify(root) {
  const { read, build, output }=decks('group-pixels');
  const result={tree:build,visibility:[],probes:[],receipts:{}};
  const json=file=>JSON.parse(readFileSync(file));
  const composition=json(join(output,'native','pptx-group-overlap','diagnostic.json'));
  assert.equal(composition.build,build);
  assert.equal(composition.source,sha256(read(fixture)));
  for(const [id,mode] of cases) {
    const folder=join(root,id);
    const saved=join(folder,'saved','P047',mode);
    const control=join(output,'controls',id,'P047');
    const reference=json(join(control,'report.json'));
    const receipt=json(join(saved,'desktop.json'));
    assert.equal(readFileSync(join(folder,'build.sha256'),'utf8').trim(),build);
    assert.equal(receipt.error,undefined);
    assert.equal(receipt.tree,build);
    assert.equal(reference.tree,build);
    assert.equal(receipt.mode,mode);
    assert.equal(receipt.fixture,fixture);
    assert.equal(receipt.source,reference.source);
    assert.equal(sha256(readFileSync(join(control,'input.pptx'))),reference.source);
    assert.equal(receipt.stages.length,reference.stages.length);
    if(id==='step-b') {
      const [step]=receipt.stages;
      assert.equal(step.step,'B');
      assert.equal(step.prior,receipt.source);
      assert.equal(step.output,sha256(readFileSync(join(saved,'B.pptx'))));
      assert.equal(step.output,reference.stages[0].to);
      assert.deepEqual(step.parts,['ppt/slides/slide3.xml']);
      assert.deepEqual(step.observed,reference.stages[0].observed);
      assert.equal(step.reopened.dirty,false);
    } else {
      const {initial,reopened,observed}=receipt.verification;
      assert.equal(initial.dirty,false);
      assert.equal(reopened.dirty,false);
      assert.notEqual(initial.id,reopened.id);
      assert.deepEqual(observed,reference.baseline);
      assert.deepEqual(receipt.frames.map(frame=>frame.view.page),['1','2','3','3']);
    }
    result.receipts[id]=receipt;
  }
  async function image(dir,frame){
    const png=readFileSync(join(root,dir,'screens','desktop-'+frame.label+'.png'));
    const img=await loadImage(png);
    const ctx=createCanvas(img.width,img.height).getContext('2d');
    ctx.drawImage(img,0,0);
    const {x,y,width,height}=frame.view.rect;
    assert(x>=0&&y>=0&&x+width<=img.width&&y+height<=img.height);
    const data=ctx.getImageData(0,0,img.width,img.height).data;
    const color=(x,y)=>{
      assert(Number.isInteger(x)&&Number.isInteger(y)&&x>=0&&y>=0&&x<img.width&&y<img.height);
      const offset=(y*img.width+x)*4;
      assert.equal(data[offset+3],255);
      return '#'+Buffer.from(data.subarray(offset,offset+3)).toString('hex').toUpperCase();
    };
    const page=ctx.getImageData(Math.floor(x),Math.floor(y),Math.ceil(x+width)-Math.floor(x),Math.ceil(y+height)-Math.floor(y));
    return {png:sha256(png),page:sha256(Buffer.from(page.data)),color,data,width:img.width,height:img.height};
  }
  const slides=[['9','2','3','4','5','6','7','8'],['7','2','3','4','5','6'],['7','2','3','4','8','5','6']];
  for(const method of ['save','copy']){
    const paths=['before-'+method,'visibility-'+method];
    const [a,b]=paths.map(id=>result.receipts[id]);
    assert.notEqual(a.source,b.source);
    for(const [index,ids] of slides.entries()){
      const n=index+1;
      const [first,last]=[a,b].map(r=>r.frames[index]);
      const expected=ids.map(i=>'slide:'+i);
      for(const {view} of [first,last]){
        assert.equal(view.page,String(n));
        assert(view.items.every(v=>v.rendered&&v.visibility==='visible'&&v.opacity==='1'&&v.rect.width>0&&v.rect.height>0));
      }
      assert.deepEqual(first.view.items.map(o=>o.key),expected);
      assert.deepEqual(last.view.items.map(o=>o.key),index===2?[...expected.slice(0,-2),'slide:6','slide:5']:expected);
      assert.deepEqual(first.view.rect,last.view.rect);
      const [prior,next]=await Promise.all([image(paths[0],first),image(paths[1],last)]);
      assert.equal(prior.page,next.page,'cropped actual slide must be identical outside the overlap diagnostic');
      assert.equal(prior.width,next.width);assert.equal(prior.height,next.height);
      let differences=0;const extent=[prior.width,prior.height,0,0];
      for(let i=0;i<prior.data.length;i+=4){
        if(prior.data[i]===next.data[i]&&prior.data[i+1]===next.data[i+1]&&prior.data[i+2]===next.data[i+2]&&prior.data[i+3]===next.data[i+3])continue;
        const x=i/4%prior.width,y=Math.floor(i/4/prior.width);
        differences++;extent[0]=Math.min(extent[0],x);extent[1]=Math.min(extent[1],y);
        extent[2]=Math.max(extent[2],x);extent[3]=Math.max(extent[3],y);
      }
      let region;
      if(index===2){
        // Match the Agent's region selector in slide coordinates, then check
        // a surrounding pixel patch in each independently captured frame.
        const rect=first.view.rect,point={x:2600000,y:1200000};
        const x=Math.round(rect.x+point.x*rect.width/12192000);
        const y=Math.round(rect.y+point.y*rect.height/6858000);
        for(const picture of [prior,next])for(let v=-4;v<=4;v++)for(let u=-4;u<=4;u++){
          assert.equal(picture.color(x+u,y+v),'#DCEFEB');
        }
        region={point,x,y,samplesPerImage:81,expected:'#DCEFEB'};
      }
      result.visibility.push({method,page:n,input:a.source,output:b.source,before:first.view,after:last.view,region,
        files:[prior.png,next.png],pageRgba:prior.page,nonPagePixels:differences,extent:differences?extent:null});
    }
  }
  const folder='step-b',control='outer';
  const b=result.receipts[folder],other=result.receipts[control];
  assert.equal(composition.steps[1].output,b.source);
  assert.equal(composition.steps[2].output,b.stages[0].output);
  assert.equal(composition.steps[3].prior,b.stages[0].output);
  assert.equal(composition.steps[3].output,other.source);
  const {slideSize,rotation,bounds,childBounds,children}=composition.steps[1].after;
  assert.deepEqual(bounds,childBounds);assert.equal(rotation,27);
  const [green,gold]=children;
  assert.equal(green.id,'5');assert.equal(gold.id,'6');
  const x0=Math.max(green.bounds.x,gold.bounds.x),y0=Math.max(green.bounds.y,gold.bounds.y);
  const width=Math.min(...children.map(c=>c.bounds.x+c.bounds.width))-x0;
  const height=Math.min(...children.map(c=>c.bounds.y+c.bounds.height))-y0;
  assert(width>0&&height>0);
  const test={x:x0+width/2,y:y0+height/4};
  const center={x:bounds.x+bounds.width/2,y:bounds.y+bounds.height/2};
  const angle=rotation*Math.PI/180,c=Math.cos(angle),s=Math.sin(angle);
  const point={x:center.x+(test.x-center.x)*c-(test.y-center.y)*s,y:center.y+(test.x-center.x)*s+(test.y-center.y)*c};
  result.overlap={x0,y0,width,height,center,test,point};
  const frames=b.frames;
  assert.deepEqual(frames.map(f=>f.label.split('-').at(-1)),['before','live','undo','redo','reopened']);
  for(const [i,f] of frames.entries()){
    const present=i===0||i===2?gold:green;
    const {rect,items}=f.view;
    assert.equal(items.at(-1).key,'slide:'+present.id);
    const im=await image(folder,f);
    const x=Math.round(rect.x+rect.width*point.x/slideSize.width);
    const y=Math.round(rect.y+rect.height*point.y/slideSize.height);
    let samples=0;
    for(let v=-4;v<=4;v++)for(let u=-4;u<=4;u++){
      assert.equal(im.color(x+u,y+v),present.fill);
      samples++;
    }
    result.probes.push({label:f.label,png:im.png,x,y,top:present.id,color:present.fill,samples});
  }
  assert.deepEqual(result.probes.map(row=>row.top),composition.probes.map(row=>row.top));
  const original=frames.at(-1),raised=other.frames.at(-1);
  const pane=original.view.rect;
  assert.deepEqual(pane,raised.view.rect);
  const title=original.view.items.find(o=>o.key==='slide:2');
  assert.deepEqual(title,raised.view.items.at(-1));
  assert.equal(title.text,'Contiguous object group');
  const lower=await image(folder,original),upper=await image(control,raised);
  let changed=0,text=0;
  for(let y=Math.floor(pane.y);y<Math.ceil(pane.y+pane.height);y++)for(let x=Math.floor(pane.x);x<Math.ceil(pane.x+pane.width);x++){
    const index=(y*lower.width+x)*4;
    if([0,1,2,3].every(k=>lower.data[index+k]===upper.data[index+k]))continue;
    const box=title.rect;
    assert(x>=box.x&&x<box.x+box.width&&y>=box.y&&y<box.y+box.height);
    if(lower.color(x,y)===green.fill&&upper.color(x,y)==='#18354B')text++;
    changed++;
  }
  assert(text>0&&changed>=text);
  result.title={lower:lower.png,upper:upper.png,box:title.rect,changed,solidGreenToInk:text};
  writeFileSync(join(output,'pixels.json'),JSON.stringify(result,null,2)+'\n',{flag:'wx'});
  console.log('P047 paired pages',result.visibility.length,'probes',result.probes.map(r=>r.color),'title',result.title);
}
