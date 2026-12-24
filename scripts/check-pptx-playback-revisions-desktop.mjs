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
import {typeInSlideShape} from './check-pptx-text-input.mjs';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { basename, join } from 'node:path';
import { readFileSync, writeFileSync } from 'node:fs';
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';

export const playbackSamples=['regressions/pptx-88-picture-anchors-and-shared-assets.pptx'];
const digest=bytes=>createHash('sha256').update(bytes).digest('hex');
const stage='.office-slideshow[open] .office-slideshow-stage';
const name=basename(playbackSamples[0]);
const screen='.document-body .slide-surface[data-document-page="1"]:not([hidden])';

function observeFrame() {
  const stage=document.querySelector('.office-slideshow[open] .office-slideshow-stage');
  if(!stage?.dataset.slideId || stage.hasAttribute('aria-busy'))return;
  const surface=stage.querySelector('.slide-surface');
  const pictures=Array.from(surface.querySelectorAll('.slide-picture-frame img'));
  return {
    page:stage.dataset.slideId,snapshot:stage.dataset.snapshot,astRevision:stage.dataset.astRevision,
    revision:stage.dataset.documentRevision,content:surface.innerText,missing:surface.dataset.unavailableAssets,
    pictures:pictures.map(img=>({id:img.closest('[data-presentation-shape]').dataset.presentationShape,
      width:img.naturalWidth,height:img.naturalHeight,ready:img.complete,data:img.src.split(',')[1]})),
  };
}

function measureAnimations(at,active) {
  const stage=document.querySelector('.office-slideshow[open] .office-slideshow-stage');
  const page=stage.querySelector('.slide-surface');
  const animations=[];
  const shapes=['2','4','3'].map(id=>{
    const node=page.querySelector('[data-presentation-shape="'+id+'"]');
    for(const item of node.getAnimations({subtree:true})){
      const effect=item.effect;
      if(effect.getTiming().duration!==4000)continue;
      if(id===active && at!==undefined){item.pause();item.currentTime=at}
      const style=getComputedStyle(effect.target);
      animations.push({id,time:item.currentTime,rotate:style.rotate,transform:style.transform});
    }
    const style=getComputedStyle(node);
    return {id,opacity:+style.opacity,transform:style.transform,rotate:style.rotate};
  });
  return {shapes,animations};
}

async function setup(ctx,label){
  const {activeDocument,evaluate,ui,call,until,host,workspace,project,savedChecklistSamples,tree,
    reopenSavedOffice,saveDocument,resize,shot}=ctx;
  const g=pptxGuideDesktopDriver(ctx);
  const path=join(project,name);
  const output=join(savedChecklistSamples,label+'.pptx');
  const record={name,build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),
    initial:digest(readFileSync(path)),steps:[]};
  const append=(operation,data)=>{
    record.steps.push({operation,...data});
    writeFileSync(join(savedChecklistSamples,label+'.json'),JSON.stringify(record,null,2)+'\n');
    console.log(label,operation);
  };
  await resize(1660,1020);
  await g.open(name);
  const id=await activeDocument();
  const invoke=async(name,input={})=>{
    let result=await host.runtime.dispatch('tool.invoke',{workspace:workspace.id,name,input:{id:await activeDocument(),...input}});
    if(result.detailResource)result=JSON.parse(host.runtime.resources.bytes(result.detailResource).toString('utf8'));
    assert.ok(result.ok,String(result.text).slice(0,230));
    return result.value??JSON.parse(result.text);
  };
  const read=async(page=1)=>{
    const reply=await invoke('document_read',{pptx:{scope:'slide',page,detail:true}});
    const {revision,cursor,dirty}=await g.status();
    assert.equal(reply.document.revision,revision);
    return {page,revision,cursor,dirty,snapshot:reply.content.snapshot,shapes:reply.content.pptx.shapes.items};
  };
  const change=async commands=>{
    const before=await read();
    await invoke('document_edit',{revision:before.revision,requestId:label+'-edit',command:{kind:'document.batch',commands}});
    const result=await read();
    assert.equal(result.cursor,before.cursor+1);
    assert.notEqual(result.snapshot,before.snapshot);
    return result;
  };
  const key=async(key,windowsVirtualKeyCode)=>{
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode});
  };
  const frame=async(page,version)=>{
    const row=await until(async()=>{
      const result=await evaluate('('+observeFrame.toString()+')()');
      return result?.page===page && (!version||result.snapshot===version) && result;
    },'show '+version+' / '+page);
    assert.equal(row.missing,undefined);
    assert.equal(row.pictures.length,page==='256'?3:2);
    for(const picture of row.pictures){
      assert.ok(picture.width>0&&picture.height>0&&picture.ready);
      picture.sha=digest(Buffer.from(picture.data,'base64'));
      delete picture.data;
    }
    return row;
  };
  const start=async version=>{
    await g.edit();
    await g.tab('放映');
    await g.tool('从头放映');
    return frame('256',version);
  };
  const end=async()=>{
    await g.cancel();
    await until(()=>evaluate('!'+ui(stage)),'leave playback');
  };
  const reopen=async()=>{
    if((await g.status()).dirty)await saveDocument();
    const bytes=readFileSync(path);
    assert.notEqual(digest(bytes),record.initial);
    writeFileSync(output,bytes);
    await reopenSavedOffice(name,screen);
    assert.notEqual(await activeDocument(),id);
    assert.ok(!(await g.status()).dirty);
    append('saved',{sha:digest(bytes)});
  };
  const history=async()=>{
    await g.history('撤销');
    await until(async()=>(await g.status()).cursor===0,'undo batch');
    const undone=await read();
    assert.equal(undone.dirty,false);
    await g.history('重做');
    await until(async()=>(await g.status()).cursor===1,'redo batch');
    await g.painted();
    const redone=await read();
    append('history',{undone,redone});
  };
  return {g,invoke,id,key,start,end,change,read,reopen,history,frame,append,shot};
}

export async function checkShowRevision(ctx){
  const {hit,until,evaluate,ui}=ctx;
  const {invoke,start,key,change,read,reopen,history,frame,end,append,shot}=await setup(ctx,'frozen');
  const opened=await read();
  const source=await start(opened.snapshot);
  append('opened',{opened,source});
  const live=await change([
    {kind:'presentation.replaceText',slideId:'256',search:'Pressure gauge inspection',replacement:'New inspection 417'},
    {kind:'presentation.replaceText',slideId:'257',search:'Service archive',replacement:'New archive 417'},
    {kind:'presentation.replaceImage',slideId:'257',shapeId:'5',imageResourceId:'ppt/media/image5.png'},
  ]);
  const title=live.shapes.find(n=>n.text==='New inspection 417');
  assert.ok(title);
  const designs=[];
  for (const scope of ['shape','text']) {
    const answer=await invoke('document_read',{pptx:{scope,slideId:'256',shapeId:title.shapeId,snapshot:live.snapshot,detail:true}});
    assert.equal(answer.content.snapshot,live.snapshot);
    assert.equal(answer.content.pptx.shape.text,title.text);
    if(scope==='text')assert.equal(answer.content.pptx.paragraphs.items[0].text,title.text);
    designs.push(answer.content);
  }
  append('designs',{live,designs});
  assert.deepEqual(await frame('256',opened.snapshot),source);
  await key('ArrowRight',39);
  const next=await frame('257',opened.snapshot);
  assert.ok(next.content.includes('Service archive') && !next.content.includes('New archive'));
  assert.equal(next.pictures[0].sha,source.pictures[0].sha);
  assert.notEqual(next.pictures[0].sha,next.pictures[1].sha);
  append('old-next',{next,live});
  await shot('frozen-next');
  const restart='.office-slideshow[open] button[aria-label="从最新版本重新放映"]:not([hidden]):not(:disabled)';
  await until(()=>evaluate('Boolean('+ui(restart)+')'),'offer an explicit restart');
  await hit('start with the latest revision',restart);
  const latest=await frame('256',live.snapshot);
  assert.ok(latest.content.includes('New inspection 417'));
  await key('ArrowRight',39);
  const updated=await frame('257',live.snapshot);
  assert.ok(updated.content.includes('New archive 417'));
  assert.equal(updated.pictures[0].sha,next.pictures[1].sha);
  assert.equal(updated.pictures[1].sha,next.pictures[1].sha);
  assert.equal((await read()).cursor,live.cursor);
  append('restarted',{latest,updated});
  await shot('restarted-next');
  await end();
  await history();
  await reopen();
  const cold=await read(2);
  assert.ok(cold.shapes.some(item=>item.text==='New archive 417'));
  const first=await start(cold.snapshot);
  assert.ok(first.content.includes('New inspection 417'));
  await key('ArrowRight',39);
  const second=await frame('257',cold.snapshot);
  assert.deepEqual(second.pictures,updated.pictures);
  await end();
  append('verified',{cold,first,second});
}

// Real click events drive the show. Seek only the generated browser animations
// so independent runs can be compared at the same time within the last cue.
export async function checkShowClicks(ctx){
  const {activeDocument,host,until,evaluate,ui}=ctx;
  const {g,invoke,change,read,history,reopen,append,shot,start,end,frame}=await setup(ctx,'clicks');
  const commands=[['2','fade'],['4','fade'],['3','spin']].map(([shapeId,preset])=>({
    kind:'presentation.addAnimation',slideId:'256',shapeId,preset,durationMs:4000,trigger:'onClick',
  }));
  const original=(await g.deck()).slides[0];
  const author=async()=>{
    const page=(await g.deck()).slides[0],n=page.elements.find(t=>t.id==='3');
    return {bounds:n.bounds,rotation:n.rotation??0,animations:page.animations.map(a=>({
      id:a.id,shape:a.targetShapeId,preset:a.preset,duration:a.durationMs,trigger:a.trigger,
    }))};
  };
  assert.equal(original.animations.length,0);
  await change(commands);
  await history();
  const base=await read(),initial=await author();
  assert.deepEqual(initial.animations.map(t=>[t.shape,t.preset,t.duration,t.trigger]),
    commands.map(t=>[t.shapeId,t.preset,t.durationMs,t.trigger]));
  const sample=(ms,active)=>evaluate('('+measureAnimations.toString()+')('+ms+','+JSON.stringify(active)+')');
  const click=async id=>{
    const target=stage+' [data-presentation-shape="'+id+'"]';
    await g.nextFrame();
    const point=await evaluate('(()=>{const r='+ui(stage)+'.getBoundingClientRect();return {x:r.left+r.width*.48,y:r.top+r.height*.2}})()');
    for(const type of ['mousePressed','mouseReleased'])await ctx.call('Input.dispatchMouseEvent',
      {type,...point,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
    await until(()=>evaluate('Boolean('+ui(target)+'?.getAnimations({subtree:true}).some(a=>a.effect.getTiming().duration===4000))'),
      'real click triggers '+id);
  };
  const capture=async label=>{
    await until(()=>evaluate(`(()=>{const c=document.querySelector('.office-slideshow[open] .office-slideshow-controls');
      return c && getComputedStyle(c).opacity==='0'})()`),'wait for the playback toolbar to fade out');
    await g.nextFrame();
    const clip=await evaluate('(()=>{const {x,y,width,height}='+ui(stage+' .slide-surface')+'.getBoundingClientRect();return {x,y,width,height,scale:1}})()');
    const png=Buffer.from((await ctx.call('Page.captureScreenshot',{format:'png',clip})).data,'base64');
    writeFileSync(join(ctx.savedChecklistSamples,label+'.png'),png);
    return {clip,sha:digest(png)};
  };
  const pass=async name=>{
    await start(base.snapshot);
    const zero=await sample(1000);
    assert.deepEqual(zero.shapes.slice(0,2).map(s=>s.opacity),[0,0]);
    await click('2');
    const first=await sample(1000,'2');
    await click('4');
    const second=await sample(1000,'4');
    assert.equal(second.shapes[0].opacity,1);
    assert.ok(second.shapes[1].opacity>0 && second.shapes[1].opacity<1);
    assert.ok(first.shapes[0].opacity>0 && first.shapes[0].opacity<1);
    assert.equal(first.shapes[1].opacity,0);
    await shot(name+'-second');
    const events=[{type:'entry'},{type:'click',target:'2'},{type:'click',target:'4'}];
    const observations=[];
    for (const count of [0,1,2]) {
      const history=Array.from({length:count},()=>({type:'click',atMs:0}));
      const snapshot=base.snapshot;
      const answer=await invoke('document_read',{pptx:{scope:'playback',slideId:'256',snapshot,timeMs:1000,history}});
      assert.equal(answer.content.snapshot,snapshot);
      const frame=answer.content.pptx;
      assert.equal(frame.timeMs,1000);
      assert.equal(frame.basis,'playback-events');
      assert.deepEqual(frame.history,history);
      const states=['2','4'].map(id=>frame.shapes.items.find(item=>item.shapeId===id).state);
      const expected=[zero,first,second][count].shapes.slice(0,2).map(shape=>
        shape.opacity===0?'hidden':shape.opacity===1?'visible':'entering');
      assert.deepEqual(states,expected);
      observations.push(frame);
    }
    append(name+'-agent',{observations});
    append(name,{events,time:1000,zero,first,second,screen:await capture(name+'-second')});
    return {zero,first,second};
  };
  const a=await pass('first');
  await end();
  assert.deepEqual(await pass('replay'),a);
  await click('3');
  const middle=await sample(2000,'3');
  append('rotating',{middle,initial,screen:await capture('rotating')});
  const spin=middle.animations.find(x=>x.id==='3');
  assert.equal(spin?.time,2000);
  assert.ok(spin.rotate!=='none' && parseFloat(spin.rotate)!==0 || spin.transform!=='none' && spin.transform!=='matrix(1, 0, 0, 1, 0, 0)');
  await shot('mid-spin');
  assert.deepEqual(await author(),initial);
  const active=await read();
  assert.equal(active.snapshot,base.snapshot);
  assert.equal(active.cursor,base.cursor);
  const editAtMidpoint=process.env.MOKREW_PPTX_417_EDIT==='live-motion';
  const title='Midpoint inspection';
  let written=active;
  if(editAtMidpoint){
    await invoke('document_edit',{revision:active.revision,requestId:'edit-at-spin',command:{
      kind:'presentation.replaceText',slideId:'256',search:'Pressure gauge inspection',replacement:title}});
    written=await read();
    assert.notEqual(written.snapshot,active.snapshot);
    assert.equal(written.cursor,active.cursor+1);
    assert.equal(written.shapes.find(s=>s.shapeId==='10').text,title);
    const retained=await frame('256',active.snapshot);
    assert.ok(retained.content.includes('Pressure gauge inspection')&&!retained.content.includes(title));
    append('live-edit',{written,retained});
  }
  await host.runtime.dispatch('document.save',{id:await activeDocument(),revision:written.revision});
  await until(async()=>!(await g.status()).dirty,'save the active author revision during the show');
  assert.deepEqual(await author(),initial);
  const during=await sample(undefined);
  assert.deepEqual(during.shapes[2],middle.shapes[2]);
  append('during-save',{active,during});
  await end();
  await reopen();
  const cold=await author();
  assert.deepEqual(cold,initial);
  append('verified',{cold});
  if(editAtMidpoint){
    const reopened=await read();
    assert.equal(reopened.shapes.find(s=>s.shapeId==='10').text,title);
    await g.edit();
    await typeInSlideShape(ctx,screen,'10',title.length,'2');
    await until(async()=>(await g.status()).dirty,'continue after midpoint save');
    const continued=await read();
    assert.equal(continued.shapes.find(s=>s.shapeId==='10').text,title+'2');
    await g.history('撤销');
    await until(async()=>!(await g.status()).dirty,'undo title');
    assert.equal((await read()).shapes.find(s=>s.shapeId==='10').text,title);
    await g.history('重做');
    await until(async()=>(await g.status()).dirty,'redo title');
    assert.deepEqual(await author(),initial);
    append('continued',{reopened,continued});
    await shot('continued');
  }
}
