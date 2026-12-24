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
import assert from 'node:assert/strict';
const pane='.office-nav:not([hidden])';
const thumb=n=>pane+' [data-slide-number="'+n+'"]';
const order=deck=>deck.slides.map(s=>s.id);
const flags=deck=>deck.slides.map(s=>s.hidden);

function observeNavigation(){
  const pane=document.querySelector('.office-nav:not([hidden])');
  const checks=window.__pptxNav=[];
  function frame(){
    const bounds=pane.getBoundingClientRect(),visible=[],pending=[],failed=[];
    const surface=document.querySelector('.document-body .slide-surface[data-document-page]:not([hidden])');
    for(const entry of pane.querySelectorAll('.office-slide-thumbnail-entry')){
      const box=entry.getBoundingClientRect();
      if(box.top>=bounds.bottom||box.bottom<=bounds.top)continue;
      const id=entry.querySelector('[data-slide-id]')?.dataset.slideId;
      visible.push(id);
      if(entry.dataset.thumbnailStatus!=='ready')pending.push(id);
      if(entry.dataset.thumbnailStatus==='error')failed.push(id);
    }
    checks.push({at:performance.timeOrigin+performance.now(),top:pane.scrollTop,visible,pending,failed,
      ready:pane.querySelectorAll('[data-thumbnail-status=ready]').length,
      scene:surface?.childElementCount?surface.dataset.slideId:null});
    if(checks.length<4000)requestAnimationFrame(frame);
  }
  requestAnimationFrame(frame);
}

export async function navigate(b){
  const {context:{mousePoint,cdpEvent,valueOf},initial,scenario,run,frames,go,enter,type,select,save,verifyDisk,reopen,
    canvas,keypress,ast,evaluate,call,ui,click,measure,now,shown,present,until,status,frameReady}=b;
  const ids=order(initial),hidden=flags(initial);
  async function selected(n){
    await until(()=>evaluate(ui(thumb(n))+'?.getAttribute("aria-current")==="page"&&'+ui(canvas(n))+'?.dataset.slideId==='+JSON.stringify(ids[n-1])),'thumbnail + scene id at '+n,6000);
  }
  async function toggle(n,action){
    const command='[role=menuitem][aria-label="'+(action?'':'取消')+'隐藏幻灯片"]:not(:disabled)';
    const old=await status();
    await measure('menu',async()=>{await click(thumb(n),1,'right');await shown(command);await frames()},{n,action});
    await measure(action?'hide':'show',async step=>{
      await click(command);step.click=now();
      const state=await until(async()=>{const v=await status();return v.revision>old.revision&&v},'visibility revision');
      step.revision=state.revision;step.accepted=now();
      await frameReady(n,state.revision);await selected(n);
      step.thumb=await evaluate(ui(thumb(n))+'.getAttribute("aria-label")');
    });
    hidden[n-1]=action;
    assert.deepEqual(flags(await ast()),hidden);
  }
  if(scenario==='scroll'){
    await evaluate('('+observeNavigation.toString()+')()');
    await frames();
    const position=await mousePoint(thumb(2));
    const scroll=()=>evaluate(ui(pane)+'.scrollTop');
    run.scrollStart=await scroll();
    for(let i=0;i<12;i++){
      await measure('scroll',async step=>{
        step.top=await scroll();
        await call('Input.dispatchMouseEvent',{type:'mouseWheel',...position,deltaX:0,deltaY:220});
        await frames();step.to=await scroll();
        step.mounted=await evaluate(ui(pane)+'.querySelectorAll("canvas,img,svg").length');
        step.visible=await evaluate('document.elementFromPoint('+position.x+','+position.y+')?.closest("[data-slide-id]")?.dataset.slideId');
      });
    }
    run.scrollEnd=await scroll();assert.ok(run.scrollEnd>run.scrollStart);
    const n=ids.length;
    await go(n);await selected(n);
    const zoom='.slide-status-tools:not([hidden]) input[data-zoom]';
    const value=await evaluate(ui(zoom)+'.value');
    const width=()=>evaluate(ui(canvas(n))+'.getBoundingClientRect().width');
    const original=await width();
    for(const next of ['157%',value])await measure('zoom',async step=>{
      step.before=await width();
      if(next===value)await click('.slide-status-tools:not([hidden]) button[aria-label="适应宽度"]');
      else await valueOf(zoom,next);
      await until(()=>evaluate(ui(zoom)+'.value==='+JSON.stringify(next)),'zoom '+next,3500);
      await frames();step.width=await width();
      assert.ok(next===value?Math.abs(step.width-original)<2:step.width>original);
      await selected(n);
    },{next});
    const last=thumb(n);
    await until(()=>evaluate(ui(last)+'.closest(".office-slide-thumbnail-entry")?.dataset.thumbnailStatus==="ready"'),'target preview ready',8000);
    await frames();
    run.navigation=await evaluate('window.__pptxNav');
    assert.ok(run.navigation.length&&run.navigation.some(f=>f.visible.length));
    assert.ok(run.navigation.every(f=>!f.failed.length&&f.visible.every(id=>ids.includes(id))));
    assert.equal(run.navigation.at(-1).scene,ids.at(-1));
    run.terminalId=ids.at(-1);run.checks.push('scroll advances, last slide identity and original zoom restored');
    return;
  }
  if(scenario==='reorder'){
    for(const i of [2,6,9,2]){await go(i);await selected(i)}
    const source=thumb(2),dest=thumb(21);
    await measure('dragSlide',async step=>{
      const start=await mousePoint(source);
      const mouse=(type,at)=>call('Input.dispatchMouseEvent',{type,...at,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:1});
      await call('Input.setInterceptDrags',{enabled:true});
      let at=start,data,dropped=false;
      try{
        await mouse('mousePressed',start);
        const [native]=await Promise.all([cdpEvent('Input.dragIntercepted'),mouse('mouseMoved',{x:start.x+11,y:start.y+10})]);
        data=native.data;
        assert.ok(data.items.some(item=>item.mimeType==='application/x-mokrew-pptx-slide'&&item.data));
        step.dragged=now();
        await evaluate(ui(dest)+'.scrollIntoView({block:"center"})');await frames();
        at=await evaluate('(()=>{const r='+ui(dest)+'.getBoundingClientRect();return {x:r.x+r.width/2,y:r.bottom-6}})()');
        const dispatch=type=>call('Input.dispatchDragEvent',{type,...at,data});
        await dispatch('dragEnter');await dispatch('dragOver');await shown('[data-slide-drop]');step.preview=now();
        await dispatch('dragOver');await dispatch('drop');dropped=true;step.dropped=now();
      }finally{
        if(data&&!dropped)await call('Input.dispatchDragEvent',{type:'dragCancel',...at,data});
        await mouse('mouseReleased',at);await call('Input.setInterceptDrags',{enabled:false});
      }
      ids.splice(20,0,ids.splice(1,1)[0]);hidden.splice(20,0,hidden.splice(1,1)[0]);
      await selected(21);await frames();
    });
    assert.deepEqual(order(await ast()),ids);
    await toggle(21,true);await toggle(21,false);
  }else await toggle(1,true);
  await save('button');
  if(scenario==='menu'){
    await enter('f2');await select(0);await type('z');
    await keypress('Escape',27);await until(async()=>!await present(b.editor),'dismiss probe');
  }
  for(const deck of [await verifyDisk(),await reopen(null,scenario==='menu'?1:21)]){
    assert.deepEqual(order(deck),ids);assert.deepEqual(flags(deck),hidden);
  }
  run.checks.push('all slide identities, order and visibility after disk and new desktop session');
}
