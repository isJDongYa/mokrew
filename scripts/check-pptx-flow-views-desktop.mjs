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
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {pathToFileURL} from 'node:url';
import assert from 'node:assert/strict';
import {createCanvas,loadImage} from '@napi-rs/canvas';

const name='arch07-input-b0d15b5a6861.pptx';
const sha=b=>createHash('sha256').update(b).digest('hex');
export const flowViewFixtures=[name];
const page='.document-body .slide-surface[data-document-page="1"]:not([hidden])';
const nav='.office-nav:not([hidden]) button[data-slide-id="256"] .slide-surface';
const show='.office-slideshow[open] .office-slideshow-stage .slide-surface';
function inspect(selector,values) {
  const paper=document.querySelector(selector);
  if(!paper)return;
  const frame=paper.getBoundingClientRect();
  if(frame.width<1)return;
  const picks=[];
  for (const text of values) {
    const box=[...paper.querySelectorAll('.slide-text-box')].find(box=>box.textContent===text);
    if (!box) return;
    const runList=[...box.querySelectorAll('.slide-text-paragraph > span')];
    const lines=[];
    let offset=0;
    for (const run of runList) {
      const walk=document.createTreeWalker(run,NodeFilter.SHOW_TEXT);
      for(let node=walk.nextNode();node;node=walk.nextNode()){
        for(let i=0;i<node.length;i++){
          const r=document.createRange();r.setStart(node,i);r.setEnd(node,i+1);
          const bounds=r.getBoundingClientRect();
          if(!bounds.height)return;
          const last=lines.at(-1);
          if(!last || Math.abs(last.top-bounds.top)>.25){
            // Read the inline baseline in its actual line without changing text.
            const marker=document.createElement('span');
            marker.style.cssText='display:inline-block;width:0;height:0;vertical-align:baseline;line-height:0';
            const end=node.splitText(i);
            end.before(marker);
            const baseline=marker.getBoundingClientRect().y-frame.top;
            marker.remove();
            node.appendData(end.data);
            end.remove();
            lines.push({start:offset,top:bounds.top,baseline,x:bounds.x-frame.x,end:offset});
          }
          lines.at(-1).end=++offset;
        }
      }
    }
    picks.push({text,owner:box.dataset.slideTextOwner,clipped:box.hasAttribute('data-slide-text-clipped'),
      scale:+box.style.getPropertyValue('--slide-text-scale'),lines});
  }
  return {width:frame.width,height:frame.height,picks};
}

export async function checkFlowViews(ctx){
  const {openOffice,resize,hit,shot,evaluate,activeDocument,host,tree,project,ui,savedChecklistSamples:out,until}=ctx;
  const {createPptxDocumentSession:open}=await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const path=join(project,name);
  const bytes=readFileSync(path);
  const source=open(path,bytes);
  const sizes=[41,80,17],ids=['3','9','11'];
  const values=sizes.map((n,i)=>String(i+1).repeat(n));
  try {
    for(const [i,shapeId] of ids.entries())
      source.apply({kind:'presentation.setShapeText',slideId:'256',shapeId,paragraphs:[
        {runs:[{text:values[i],fontSize:24,fontFamily:'Courier New'}]}]});
    writeFileSync(path,source.serialize());
  }finally{source.close()}
  const data=readFileSync(path);
  writeFileSync(join(out,'input.pptx'),data);
  const report={name,input:sha(data),original:sha(bytes),build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),views:[]};
  const publish=()=>writeFileSync(join(out,'measures.json'),JSON.stringify(report,null,2));
  await resize(1720,1050);
  await openOffice(name,page);
  await hit('edit measured frames','.document-mode[aria-label="编辑"]');
  const id=await activeDocument(),status=()=>host.runtime.dispatch('document.status',{id});
  await until(async()=>(await status()).mode==='edit','enter slide editing');
  const before=await status();
  const session=host.runtime.tree.startById('mokrew.document.pptx').get(id).native;
  const ast=session.ast(),size=ast.presentation.slideSize;
  const {snapshot,pptx}=session.preview({view:'pptx-agent-ast',selector:{page:1,scope:'layout',limit:40,detail:true}});
  report.snapshot=snapshot;report.size=size;
  report.measured=ids.map(id=>pptx.boxes.items.find(b=>b.shapeId===id));
  const output=session.preview({view:'pptx-agent-page',selector:{page:1,width:1800,snapshot}});
  const destination=join(project,'Slide text output.png');
  const receipt=await host.runtime.dispatch('document.save',{workspace:ctx.workspace.id,id,copy:'pptx-output',
    path:destination,revision:before.revision,base64:Buffer.from(output.bytes).toString('base64')});
  const stored=readFileSync(destination);
  assert.equal(sha(stored),sha(output.bytes));
  assert.equal(receipt.version,sha(stored));
  report.receipt=receipt;
  writeFileSync(join(out,'static.png'),stored);
  assert.equal(output.snapshot,snapshot);
  const img=await loadImage(stored);
  const canvas=createCanvas(img.width,img.height),context=canvas.getContext('2d');
  context.drawImage(img,0,0);
  report.static={width:img.width,height:img.height,sha:sha(output.bytes),bands:[]};
  for (const box of report.measured){
    const bands=[];
    for (const line of box.lines){
      const x=Math.round(line.bounds.x*img.width/size.width),y=Math.round(line.bounds.y*img.height/size.height);
      const w=Math.max(1,Math.round(line.bounds.width*img.width/size.width)),h=Math.max(1,Math.round(line.bounds.height*img.height/size.height));
      const {data}=context.getImageData(x,y,w,h);
      let pixels=0;
      for(let j=0;j<data.length;j+=4)if(data[j]+data[j+1]+data[j+2]<585&&data[j+3])pixels++;
      assert.ok(pixels>10,JSON.stringify([x,y,w,h,pixels]));
      bands.push(pixels);
    }
    report.static.bands.push(bands);
  }
  publish();
  const capture=async(type,selector)=>{
    await until(()=>evaluate('Boolean('+ui(selector)+'?.offsetWidth)'),'show '+type);
    await evaluate('document.fonts.ready.then(()=>new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true)))))');
    const actual=await until(()=>evaluate('('+inspect.toString()+')('+JSON.stringify(selector)+','+JSON.stringify(values)+')'),type+' text positions');
    for(const [i,pick] of actual.picks.entries()){
      const measured=report.measured[i];
      pick.expected=measured.lines.map(l=>l.end);
      pick.delta=pick.lines.map((l,j)=>l.baseline-(measured.lines[j]?.baseline[0].y??0)*actual.height/size.height);
      console.log(type,ids[i],pick.owner,pick.scale.toFixed(4),measured.scale.toFixed(4),pick.lines.map(l=>l.end),pick.expected,pick.delta.map(v=>v.toFixed(2)));
    }
    report.views.push({type,...actual});publish();
    await shot('flow-'+type);
  };
  await capture('editor',page);
  await capture('thumbnail',nav);
  await hit('presentation commands','.document-ribbon [role=tab][aria-label="放映"]');
  await hit('play from first','.document-ribbon button[aria-label="从头放映"]:enabled');
  await capture('first',show);
  await hit('end show','.office-slideshow[open] button[aria-label="关闭"]');
  assert.equal(session.ast(),ast);
  assert.equal((await status()).cursor,before.cursor);
  assert.equal(sha(readFileSync(path)),report.input);
  for (const {picks} of report.views)for(const [i,p]of picks.entries()){
    assert.equal(p.owner,'engine');
    assert.deepEqual(p.lines.map(l=>l.end),p.expected);
    assert.ok(p.delta.every(delta=>Math.abs(delta)<=1));
    assert.equal(p.clipped,report.measured[i].clippedRanges.length>0);
    assert.equal(p.scale,report.measured[i].scale);
  }
}
