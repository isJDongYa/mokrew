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
import {Worker} from "node:worker_threads";
import {once} from "node:events";
// Extra desktop scenarios for PPTX performance checklist E and R.
// All navigation, dirty state and tab actions use the displayed controls.
import assert from 'node:assert/strict';
import { readFileSync,writeFileSync,existsSync,mkdirSync } from 'node:fs';
import { join } from 'node:path';
import { execFileSync } from 'node:child_process';
const pane='.office-nav:not([hidden])';
const thumb=n=>pane+' [data-slide-number="'+n+'"]';
const tab=file=>'.tab button.title[aria-label="'+file+'"]';
const hidePage=async(b,page)=>{await b.click(thumb(page),1,'right');await b.click('[role=menuitem][aria-label="隐藏幻灯片"]:not(:disabled)')};
function observeThumbnails(){
  const root=document.querySelector('.office-nav:not([hidden])');
  const stats={events:[],viewport:[],maxQueued:0,withdrawn:0,maxPending:0,missing:0,mismatch:0,abandoned:0};
  const jobs=new Set(),waiting=new Map();
  const stamp=()=>performance.timeOrigin+performance.now();
  // Observe both versions from the same 100px prefetch boundary. Some
  // thumbnails start synchronously, before the independent observer runs.
  const viewport=new IntersectionObserver(entries=>{
    for(const {target,isIntersecting} of entries){
      const entry=target.closest('.office-slide-thumbnail-entry');
      if(!entry||!entry.isConnected)continue;
      const row=entry.querySelector('[data-slide-number]');
      const status=entry.dataset.thumbnailStatus;
      if(isIntersecting&&!status)waiting.set(entry,stamp());
      if(!isIntersecting&&waiting.delete(entry))stats.withdrawn++;
      stats.maxQueued=Math.max(stats.maxQueued,waiting.size);
      stats.viewport.push({at:stamp(),page:row.dataset.slideNumber,id:row.dataset.slideId,
        status:status??'unstarted',isIntersecting,queued:waiting.size});
    }
  },{root,rootMargin:'100px 0px'});
  for(const paper of root.querySelectorAll('[data-slide-number] .slide-surface'))viewport.observe(paper);
  const cancel=()=>{
    for(const node of jobs)if(!node.isConnected){jobs.delete(node);stats.abandoned++}
    for(const node of waiting.keys())if(!node.isConnected){waiting.delete(node);stats.withdrawn++}
  };
  const observer=new MutationObserver(records=>{
    cancel();
    for(let i=0;i<records.length;i++){
      const record=records[i];
      if(record.attributeName!=='data-thumbnail-status')continue;
      const entry=record.target,next=records.slice(i+1).find(r=>r.target===entry&&r.attributeName===record.attributeName);
      const status=next?next.oldValue:entry.dataset.thumbnailStatus;
      if(!entry.isConnected){stats.abandoned++;continue}
      const row=entry.querySelector('[data-slide-number]'),paper=row?.querySelector('.slide-surface');
      if(!row||!paper){stats.missing++;continue}
      const queued=waiting.get(entry);
      waiting.delete(entry);
      if(status==='loading')jobs.add(entry);
      else jobs.delete(entry);
      if(row.dataset.slideId!==paper.dataset.slideId)stats.mismatch++;
      stats.maxPending=Math.max(stats.maxPending,jobs.size);
      stats.events.push({at:stamp(),page:row.dataset.slideNumber,id:row.dataset.slideId,status,pending:jobs.size,
        revision:paper.dataset.documentRevision,ast:paper.dataset.astRevision,
        waitMs:queued===undefined?undefined:stamp()-queued});
    }
  });
  observer.observe(root,{subtree:true,childList:true,attributes:true,attributeOldValue:true,attributeFilter:['data-thumbnail-status']});
  window.__thumbnailReport=()=>{
    cancel();observer.disconnect();viewport.disconnect();
    return {...stats,pending:jobs.size,queued:waiting.size};
  };
}
async function navigation(b){
  const {run,initial,key,evaluate,ui,until,measure,click,canvas,frameReady,frames,now,present}=b;
  const pick=async n=>{
    await frameReady(n,run.initialRevision);
    const identity=await evaluate(`(()=>{const row=${ui(thumb(n))},paper=row.querySelector('.slide-surface'),canvas=${ui(canvas(n))};
      if(!paper||!canvas)return null;
      return {id:canvas.dataset.slideId,thumbnail:paper.dataset.slideId,selected:row.getAttribute('aria-current'),
        revision:canvas.dataset.documentRevision,thumbRevision:paper.dataset.documentRevision,
        ast:canvas.dataset.astRevision,thumbAst:paper.dataset.astRevision};
    })()`);
    assert.equal(identity.id,initial.slides[n-1].id);
    assert.equal(identity.thumbnail,identity.id);assert.equal(identity.selected,'page');
    assert.equal(identity.revision,identity.thumbRevision);assert.equal(identity.ast,identity.thumbAst);
    return identity;
  };
  const ready=n=>until(()=>evaluate(ui(thumb(n))+'?.closest(".office-slide-thumbnail-entry")?.dataset.thumbnailStatus==="ready"'),
    'viewport thumbnail '+n);
  await ready(1);run.first=await pick(1);
  await evaluate('('+observeThumbnails.toString()+')()');
  const profile=process.env.MOKREW_UI_PROBE && process.env.MOKREW_UI_PROFILE==='1';
  if(profile){
    await b.call('Profiler.enable');
    await b.call('Profiler.start');
  }
  if(key!=='P046'){
    const middle=Math.ceil(run.pages/2);
    for(const n of [middle,run.pages,1])await measure('scroll-to-visible',async step=>{
      await evaluate(ui(thumb(n))+'.scrollIntoView({block:"center",behavior:"instant"})');
      step.scrolled=now();await ready(n);step.ready=now();await frames();
      step.visible=await evaluate(`(()=>{const root=${ui(pane)},box=root.getBoundingClientRect();
        return [...root.querySelectorAll('[data-slide-number]')].filter(el=>{
          const r=el.getBoundingClientRect();return r.height&&r.bottom>box.top&&r.top<box.bottom;
        }).map(el=>({page:Number(el.dataset.slideNumber),id:el.dataset.slideId,paper:el.querySelector('.slide-surface')?.dataset.slideId,
          status:el.closest('.office-slide-thumbnail-entry')?.dataset.thumbnailStatus}))})()`);
      assert(step.visible.some(v=>v.page===n));
      for(const row of step.visible){await ready(row.page);assert.equal(row.id,initial.slides[row.page-1].id);assert.equal(row.paper,row.id)}
      await frames();
    },{n});
    await measure('rapid-scroll',async step=>{
      const targets=[middle+9,run.pages-12,middle+15,1];step.targets=targets;
      for(const target of targets){
        await evaluate(ui(thumb(target))+'.scrollIntoView({block:"center",behavior:"instant"})');
        await evaluate('new Promise(resolve=>requestAnimationFrame(()=>resolve(true)))');
      }
      await ready(1);await frames();step.identity=await pick(1);
    });
  }
  const withImages=b.scenario==='renderImages';
  if(withImages)assert(['P046','B300'].includes(key));
  const page=withImages?(key==='B300'?run.pages:9):key==='P115'?3:2;
  if(withImages){
    await evaluate(ui(thumb(page))+'.scrollIntoView({block:"center",behavior:"instant"})');
    await ready(page);
    await frames();
  }
  await measure('select-to-hit',async step=>{
    await click(thumb(page));step.clicked=now();
    await until(()=>present(canvas(page)),'chosen slide surface');step.mounted=now();
    step.layout=await evaluate(`(() => {
      const box=${ui(canvas(page))}.getBoundingClientRect();
      return {width:box.width,height:box.height};
    })()`);
    assert(step.layout.width>0&&step.layout.height>0);
    step.laidOut=now();
    step.glyph=await evaluate(`document.fonts.ready.then(()=>{
      const root=${ui(canvas(page))};
      const line=[...root.querySelectorAll('[data-slide-text-offset]')].find(el=>el.firstChild?.nodeType===3&&el.firstChild.length);
      if(!line) return;
      const range=document.createRange();
      range.setStart(line.firstChild,0);range.setEnd(line.firstChild,1);
      const rect=range.getBoundingClientRect();
      return {width:rect.width,height:rect.height,font:getComputedStyle(line).fontFamily,status:document.fonts.status};
    })`);
    assert(step.glyph?.width>0&&step.glyph.height>0&&step.glyph.status==='loaded','first glyph must have layout and loaded fonts');
    step.fonts=now();
    await until(()=>evaluate(ui(canvas(page))+'?.dataset.documentRevision==='+JSON.stringify(String(run.initialRevision))),
      'await assets of the selected revision');
    step.decoded=await evaluate(`Promise.all([...${ui(canvas(page))}.querySelectorAll("img")].map(async image=>{
      await image.decode();
      return {width:image.naturalWidth,height:image.naturalHeight};
    }))`);
    if(withImages)assert.ok(step.decoded.length,'the selected page must contain a real image or poster');
    assert.ok(step.decoded.every(image=>image.width>0&&image.height>0),'all page images must decode');
    step.images=now();step.identity=await pick(page);step.frame=now();
    const shape=b.shape(page,'2');
    const point=await evaluate(`(()=>{
      const el=${ui(shape)},glyph=el.querySelector('[data-slide-text-offset]')?.firstChild;
      const range=document.createRange();
      if(glyph?.length){range.setStart(glyph,0);range.setEnd(glyph,1)}
      const box=glyph?.length?range.getBoundingClientRect():el.getBoundingClientRect();
      const x=box.x+box.width/2,y=box.y+box.height/2;
      return document.elementFromPoint(x,y)?.closest('.slide-surface')?{x,y}:undefined;
    })()`);
    assert(point,'hit test must be on the actual slide');
    for(const type of ['mousePressed','mouseReleased'])await b.call('Input.dispatchMouseEvent',{type,...point,
      button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
    await until(()=>evaluate(ui(shape)+'?.classList.contains("office-active-object")||'+ui(shape)+'?.getAttribute("aria-selected")==="true"'),
      'canvas selection follows the current slide',2500);
    await frames();
  },{page});
  if(profile){
    const result=await b.call('Profiler.stop');
    await b.call('Profiler.disable');
    writeFileSync(join(process.env.MOKREW_UI_OUTPUT,'navigation.cpuprofile'),JSON.stringify(result.profile));
  }
  run.thumbnails=await evaluate('window.__thumbnailReport()');
  assert.equal(run.thumbnails.mismatch,0);assert.equal(run.thumbnails.missing,0);
  run.checks.push('Thumbnail, page identity, revision, title shape and hit agree');
}
export async function renderScenario(b){
  if(b.scenario==='renderPages'||b.scenario==='renderImages')return navigation(b);
  if(b.scenario==='renderSwitch')return switchDecks(b);
  if(b.scenario==='renderClose')return closeDecks(b);
  if(b.scenario==='renderCancel')return cancelOpen(b);
  if(b.scenario==='renderPrint')return printDeck(b);
  if(b.scenario==='renderMedia'||b.scenario==='renderShow'){
    const play=b.scenario==='renderMedia'?mediaDeck:playSlides;
    if(!process.env.MOKREW_UI_PROBE||process.env.MOKREW_UI_PROFILE!=='1')return play(b);
    await b.call('Profiler.enable');
    await b.call('Profiler.setSamplingInterval',{interval:125});
    await b.call('Profiler.start');
    try{return await play(b)}
    finally{
      const {profile}=await b.call('Profiler.stop');
      await b.call('Profiler.disable');
      writeFileSync(join(process.env.MOKREW_UI_OUTPUT,b.scenario+'.cpuprofile'),JSON.stringify(profile));
    }
  }
  throw new Error('Unknown rendering scenario '+b.scenario);
}

async function openAdditional(b,name){
  const {measure,context,canvas,id,until,frames,now,status,run,ui,evaluate}=b;
  const path=join(context.project,name);
  const sha=b.sha(readFileSync(path));
  (run.inputs??={})[name]=sha;
  await measure('additional-open',async step=>{
    const file='.file-row[aria-label="'+name+'"]';
    await b.click(file);step.clicked=now();
    await until(async()=>{try{
      const active=await status();
      return active.path===path&&await evaluate('Boolean('+ui(canvas(1))+'?.dataset.documentRevision)');
    }catch{return false}},'new tab '+name);
    step.mounted=now();await frames();step.id=await id();
  },{name});
  return {id:await id(),path,sha,name};
}
function applicationRss(pid){
  const processes=execFileSync('/bin/ps',['-axo','pid=,ppid=,rss=,command='],{encoding:'utf8',maxBuffer:8e6}).trim().split('\n')
    .map(row=>row.trim().split(/\s+/u)).map(([id,parent,rss,...command])=>({
      id:Number(id),parent:Number(parent),bytes:Number(rss)*1024,renderer:command.includes('--type=renderer')}));
  const own=processes.find(p=>p.id===pid);
  const renders=processes.filter(p=>p.parent===pid&&p.renderer);
  return {main:own?.bytes,renderers:renders.map(p=>p.bytes)};
}
function activeSession(context,id) {
  try { return context.host.runtime.tree.startById('mokrew.document.pptx').get(id).native }
  catch(error) { if(error.message!=='格式引擎中文档未打开') throw error }
}
async function inventory(b,stage){
  const {context,call,run,now}=b;
  const docs=context.host.runtime.store.read().documents?.filter(x=>x.format==='pptx')??[];
  const active=[];
  for(const doc of docs){
    const instance=activeSession(context,doc.id);if(!instance)continue;
    active.push({id:doc.id,revision:doc.revision,dirty:doc.cursor!==doc.cleanCursor,cache:instance?.pageCacheStats(),
      retained:instance?.retainedState()});
  }
  const renderer=await call('Runtime.getHeapUsage');
  const metrics=(await call('Performance.getMetrics')).metrics;
  const counters=Object.fromEntries(metrics.filter(item=>['Documents','Nodes','JSEventListeners','LayoutCount','TaskDuration'].includes(item.name))
    .map(item=>[item.name,item.value]));
  const snapshot={stage,at:now(),active,recordIds:docs.map(doc=>doc.id),host:process.memoryUsage(),handles:process.getActiveResourcesInfo().sort(),
    application:applicationRss(context.desktopPid),renderer,counters};
  (run.inventory??=[]).push(snapshot);return snapshot;
}
async function switchDecks(b){
  const {context,run,click,shown,measure,now,frames,until,present,frameReady,id,status,ast,canvas}=b;
  const first={id:run.documentId,name:b.name,path:b.path,sha:b.sha(b.input),page:1};
  const mark=async item=>{
    if(await present(b.edit))await click(b.edit);
    await shown(b.readOnly);await frames();
    if(item.page!==1)await b.go(item.page);
    const prior=await status();assert.equal(prior.id,item.id);assert(!prior.dirty);
    await hidePage(b,item.page);
    await until(async()=>{const s=await status();return s.dirty&&s.revision>prior.revision},'hidden page in memory');
    const state=await status();item.revision=state.revision;
    const deck=await ast();item.pages=deck.slides.length;
    item.hidden=deck.slides.flatMap((s,i)=>s.hidden?[i+1]:[]);
    assert(item.hidden.includes(item.page));
  };
  await mark(first);
  await context.toggleMax(false);await frames();
  const second={...await openAdditional(b,b.names.P115),page:3};
  await context.toggleMax(true);await frames();
  await mark(second);
  assert.notEqual(first.id,second.id);
  await inventory(b,'two-live');
  for(let round=1;round<=3;round++)for(const item of [first,second]){
    await measure('switch-to-dirty',async step=>{
      await click(tab(item.name));step.clicked=now();
      await until(async()=>{try{return await id()===item.id}catch{return false}},'tab identity');
      step.tab=now();await shown(canvas(item.page));step.mounted=now();await frameReady(item.page,item.revision);
      const view=await status();assert.equal(view.revision,item.revision);assert(view.dirty);
      step.frames=now();
      const deck=await ast();
      assert.equal(deck.slides.length,item.pages);
      assert.deepEqual(deck.slides.flatMap((s,i)=>s.hidden?[i+1]:[]),item.hidden);
      assert.equal(b.sha(readFileSync(item.path)),item.sha);
    },{round,name:item.name,page:item.page});
    if(round===2){
      let next=item.page+1;while(item.hidden.includes(next))next++;await b.go(next);
      await hidePage(b,next);
      await until(async()=>(await status()).revision>item.revision,'targeted edit');
      item.revision=(await status()).revision;item.page=next;
      const deck=await ast();assert(deck.slides[next-1].hidden);
      item.hidden=deck.slides.flatMap((s,i)=>s.hidden?[i+1]:[]);
    }
  }
  const final=await inventory(b,'after-switching');
  assert.equal(final.active.length,2);assert(final.active.every(s=>s.dirty));
  run.checks.push('two dirty decks retain independent hidden flags, positions and revisions');
}
async function closeDecks(b){
  const {context,run,measure,now,frames,until,present,click}=b;
  await context.toggleMax(false);await frames();
  const current={name:b.name,id:run.documentId,path:b.path,sha:b.sha(b.input)};
  const opened=new Map();
  const candidate=process.env.MOKREW_UI_OUTPUT.endsWith('-after');
  // Observe actual session/snapshot reuse without pinning either in memory.
  const identity=new WeakMap(),seen=new Map();
  let serial=0;
  const token=object=>{
    if(!identity.has(object))identity.set(object,++serial);
    return identity.get(object);
  };
  run.reopenIdentity=[];
  for(const [i,name] of [b.name,b.names.P046,b.names.P115,b.name,b.names.P046,b.names.P115].entries()){
    const item=i===0?current:await openAdditional(b,name);
    if(opened.has(name))assert.equal(item.id,opened.get(name),'cleanup must preserve the real document id');
    opened.set(name,item.id);
    const state=await inventory(b,'open-'+i);
    assert(state.active.some(s=>s.id===item.id));
    const instance=context.host.runtime.tree.startById('mokrew.document.pptx').get(item.id).native;
    const identityPair={native:token(instance),ast:token(instance.ast())};
    const previous=seen.get(item.id);
    if(previous){
      const sameSession=previous.native===identityPair.native,sameAst=previous.ast===identityPair.ast;
      run.reopenIdentity.push({name,id:item.id,previous,current:identityPair,sameSession,sameAst});
      if(candidate)assert(!sameSession&&!sameAst);
    }
    seen.set(item.id,identityPair);
    await measure('close-and-release',async step=>{
      await click(tab(name)+' ~ .tab-close');step.clicked=now();
      await until(async()=>!await present(tab(name)),'closed tab '+name);
      step.removed=now();await frames();
      if(candidate)await until(()=>!activeSession(context,item.id),'released parsed tree '+name,8000);
      step.checked=now();
      await new Promise(resolve=>setTimeout(resolve,400));
      const entry=context.host.runtime.store.read().documents.find(doc=>doc.id===item.id);
      assert.equal(entry.path,item.path);assert.equal(entry.cursor,entry.cleanCursor);assert.equal(entry.history.length,0);
      step.active=Boolean(activeSession(context,item.id));step.retained=instance.retainedState();
      if(candidate) {
        assert(!step.active);assert(Object.values(step.retained).every(n=>n===0));
      }
    },{name,i});

    const after=await inventory(b,'close-'+i);
    if(candidate)assert.equal(after.active.length,0);
    assert.equal(b.sha(readFileSync(item.path)),item.sha);
  }
  await frames();const last=await inventory(b,'settled');
  assert.equal(last.recordIds.length,3);
  if(candidate)assert.equal(last.active.length,0);
  run.checks.push('six clean closures kept original SHA, three document ids and unchanged history');
  if(candidate)run.checks.push('no live documents or retained native AST after close');
}

const ribbon='.document-ribbon:not([hidden])';
const show='.office-slideshow[open]';
const stage=show+' .office-slideshow-stage';
const button=(label,inside=show)=>inside+' button[aria-label="'+label+'"]:not(:disabled)';
const showTab=ribbon+' [role=tab][aria-label="放映"]';
function showObserver(nextButton) {
  const events=[],animations=[],seen=new WeakSet(),stamp=()=>performance.timeOrigin+performance.now();
  const clicks=[];
  const advance=event=>{
    if(event.isTrusted&&event.target?.closest?.(nextButton))clicks.push({at:stamp(),offset:events.length});
  };
  document.addEventListener('click',advance,true);
  const stable=ordinal=>{
    const last=events.slice(-3);
    if(last.length<3||!last.every(e=>!e.transition&&!e.motions))return false;
    if(!ordinal)return true;
    // A cut may finish without creating any Web Animation. Do not count
    // callbacks from the outgoing slide, or from before this click.
    const click=clicks[ordinal-1];
    if(!click||clicks.length!==ordinal||events.length<click.offset+3)return false;
    const slide=document.querySelector('.office-slideshow[open] .office-slideshow-stage')?.dataset.slideId;
    if(!slide||!last.every(e=>e.slide===slide&&e.at>click.at))return false;
    const next=document.querySelector(nextButton);
    if(!next?.getClientRects().length||next.getAttribute('aria-disabled')==='true')return false;
    return {slide,click,frames:last.map(e=>e.at),checked:stamp()};
  };
  let raf;
  const watch=()=>{
    const root=document.querySelector('.office-slideshow[open] .office-slideshow-stage');
    if(root) {
      const motions=root.getAnimations({subtree:true});
      for(const motion of motions) {
        if(seen.has(motion))continue;
        seen.add(motion);
        const target=motion.effect?.target;
        const event={id:root.dataset.slideId,first:stamp(),duration:motion.effect?.getTiming().duration,
          mode:target?.dataset.transitionPlayback,shape:target?.closest('[data-presentation-shape]')?.dataset.presentationShape,
          attributes:[...new Set(motion.effect.getKeyframes().flatMap(frame=>Object.keys(frame).filter(name=>
            !['offset','computedOffset','easing','composite'].includes(name))))]};
        animations.push(event);
        motion.addEventListener('finish',()=>event.finish=stamp(),{once:true});
        motion.addEventListener('cancel',()=>event.cancel=stamp(),{once:true});
      }
      events.push({at:stamp(),slide:root.dataset.slideId,motions:motions.filter(a=>a.playState==='running').length,
        transition:root.querySelector('[data-transition-playback]')?.dataset.transitionPlayback});
    }
    raf=requestAnimationFrame(watch);
  };
  watch();
  window.__showMotion={events,animations,stable,stop:()=>{
    cancelAnimationFrame(raf);
    document.removeEventListener('click',advance,true);
  }};
}
async function playSlides(b) {
  const {initial,click,frames,measure,until,evaluate,ui,now,frameReady,run}=b;
  const at=n=>until(()=>evaluate(ui(stage)+'?.dataset.slideId==='+JSON.stringify(initial.slides[n-1].id)),'present page '+n,6000);
  let advances=0;
  const stable=(ordinal=0)=>until(()=>evaluate('window.__showMotion.stable('+ordinal+')'),
    'finish authored animation or transition',7000);
  const count=b.key==='P095'?6:3;
  run.plans=initial.slides.slice(0,count).map(s=>({id:s.id,transition:s.transition,animation:s.animations}));
  await click(showTab);
  await evaluate('('+showObserver.toString()+')('+JSON.stringify(button('下一页'))+')');
  try {
    await measure('editor-to-show',async step=>{
      await click(button('从头放映',ribbon));step.trigger=now();await at(1);await frames();step.frame=now();
      step.size=await evaluate('(()=>{const r='+ui(stage)+'.getBoundingClientRect();return {width:r.width,height:r.height,scale:devicePixelRatio}})()');
      assert(step.size.width>0&&step.size.height>0);
      await stable();
    });
    for(let n=1;n<count;n++){
      for(let k=0;k<12;k++){
        let advanced=false;
        await measure('play-next',async step=>{
          await click(button('下一页'));step.trigger=now();await frames();step.frame=now();
          step.stable=await stable(++advances);
          step.id=await evaluate(ui(stage)+'.dataset.slideId');
          assert.equal(step.id,step.stable.slide);
          advanced=step.id===initial.slides[n].id;
          assert(advanced||step.id===initial.slides[n-1].id);
          await b.shown(button('下一页'));step.nextAvailable=now();
        },{n,k});
        if(advanced)break;
      }
      await at(n+1);
    }
    if(count===6){
      const effects=run.steps.filter(s=>s.label==='play-next'&&s.n===5);
      run.expectedCues=initial.slides[4].animations.length;run.playedCues=effects.length-1;
      if(process.env.MOKREW_UI_OUTPUT.endsWith('-after')) {
        assert.equal(run.playedCues,run.expectedCues);
        assert.equal(initial.slides[4].animations[1].timingOnly,true);
      }
      assert(effects.slice(0,-1).every(s=>s.id===initial.slides[4].id));
    }
    await measure('return-to-editor',async step=>{
      await click(button('关闭'));step.trigger=now();
      await until(async()=>!await b.present(show),'close show');
      await frameReady(1,run.initialRevision);
    });
  }finally{
    run.motion=await evaluate('(()=>{const {events,animations,stop}=window.__showMotion;stop();return {events,animations}})()');
  }
  assert.deepEqual([...new Set(run.motion.events.map(e=>e.slide).filter(Boolean))],run.plans.map(s=>s.id));
  assert(run.motion.animations.some(a=>a.duration===1250&&a.finish));
  if(count===6){
    const native=run.motion.animations.filter(a=>a.id===initial.slides[4].id&&a.duration===400&&a.finish);
    assert.equal(native.length,run.playedCues);
    run.omittedCues=run.expectedCues-native.length;
    if(process.env.MOKREW_UI_OUTPUT.endsWith('-after')) {
      assert.deepEqual(native[1].attributes,[]);
      assert(native[0].attributes.includes('opacity'));assert(native[2].attributes.includes('opacity'));
    }
  }
  assert.equal((await b.status()).revision,run.initialRevision);
  run.checks.push('first three pages in order, morph finished, editor returned to original page at original revision');
}

async function printDeck(b) {
  const {click,measure,evaluate,ui,frames,now,until,call,run,context}=b;
  const modal='.office-slide-print-preview[open]',paper=modal+' .office-slide-print-paper';
  const layout=modal+' select[aria-label="打印内容"]';
  const hidden=modal+' input[aria-label="打印隐藏幻灯片"]';
  const output=button('导出 PDF',modal);
  await click(b.readOnly);await b.shown(b.edit);await frames();
  run.printRevision=(await b.status()).revision;
  const preview=()=>evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(paper)}), sheet => {
    const frames=[sheet,...sheet.querySelectorAll('[data-print-source-slide]')].filter(el=>el.dataset.printSourceSlide);
    return {slides:frames.map(el=>Number(el.dataset.printSourceSlide)),text:sheet.innerText,
      fields:[...sheet.querySelectorAll(':scope > .slide-shape [data-slide-field="slidenum"]')].map(el=>el.textContent),
      paper:Number(sheet.dataset.slidePrintPaper),
      rects:frames.map(el=>{const r=el.getBoundingClientRect();return {width:r.width,height:r.height}})};
  })`);
  const visible=[1,2,3,5,6];
  for(const [format,include] of [['slides',false],['handouts3',false],['notes',false],['slides',true]]) {
    const tag=format+(include?'-hidden':'');
    const dir=join(process.env.MOKREW_UI_OUTPUT,tag);
    mkdirSync(dir);
    const path=join(dir,b.name.replace(/\.pptx$/u,'.pdf'));
    const pages=include?[1,2,3,4,5,6]:visible,n=format==='handouts3'?3:1;
    const expected=Array.from({length:Math.ceil(pages.length/n)},(_,i)=>pages.slice(i*n,i*n+n));
    await measure('print-preview',async step=>{
      await click(button('打印预览','.document-reading-controls'));
      await b.shown(layout);
      if(await evaluate(ui(layout)+'.value')!==format)await context.valueOf(layout,format);
      if(include)await click(hidden);
      step.settings=now();
      await until(async()=>{const [first]=await preview();return first?.slides.length===expected[0].length&&first.rects.every(r=>r.height>1)},'first printable sheet');
      await frames();step.first=now();
      await until(async()=>{const rows=await preview();return rows.length===expected.length&&rows.at(-1).slides.at(-1)===6},'last printable sheet');
      await b.shown(output);await frames();step.last=now();
      step.sheets=await preview();
      assert.deepEqual(step.sheets.map(row=>row.slides),expected);
      for(const [i,sheet] of step.sheets.entries()){
        assert.equal(sheet.paper,i+1);assert(sheet.rects.every(r=>r.width>1&&r.height>1));
        if(format==='handouts3')assert.deepEqual(sheet.fields,[String(i+1)]);
        if(format==='notes')assert(sheet.text.includes('Slide '+pages[i]+' briefing notes'));
      }
    },{tag});
    await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:dir});
    try{
      await measure('print-file',async step=>{
        await click(output);step.trigger=now();
        await until(()=>existsSync(path)&&readFileSync(path).subarray(-32).includes(Buffer.from('%%EOF')),'finalized local PDF');
        const bytes=readFileSync(path);step.fileBytes=bytes.length;step.sha=b.sha(bytes);
      },{tag});
      const info=execFileSync('pdfinfo',[path],{encoding:'utf8'});
      const count=Number(/^Pages:\s+(\d+)$/mu.exec(info)?.[1]);
      assert.equal(count,expected.length);
      const text=JSON.parse(execFileSync('swift',['-e',`
import Foundation
import PDFKit
let pdf = PDFDocument(url: URL(fileURLWithPath: CommandLine.arguments[1]))!
let pages = (0..<pdf.pageCount).map { pdf.page(at:$0)?.string ?? "" }
print(String(decoding:try JSONEncoder().encode(pages),as:UTF8.self))
`,path],{encoding:'utf8'}));
      assert.equal(text.length,count);
      const headings=['Layout color mapping','Local placeholder position','Master strip hidden',
        'Sunset palette','Local background','Master paper fallback'];
      for(const [i,body] of text.entries()){
        const normalized=body.replace(/\s+/gu,' ');
        const actual=headings.map((heading,index)=>({index:index+1,offset:normalized.indexOf(heading)}))
          .filter(item=>item.offset!==-1).sort((a,b)=>a.offset-b.offset).map(item=>item.index);
        assert.deepEqual(actual,expected[i]);
        if(format==='notes') {
          assert(normalized.includes('Slide '+pages[i]+' briefing notes'));
          assert(normalized.trim().endsWith('Field operations · Notes '+(pages[i]+6)));
        }
        if(format==='handouts3')assert(normalized.trim().endsWith('Field operations · Handout '+(i+1)));
      }
      (run.outputs??=[]).push({tag,count,text});
    }finally{await call('Page.setDownloadBehavior',{behavior:'default'})}
    await click(button('关闭',modal));await frames();
  }
  if(process.env.MOKREW_UI_PRINT_REUSE==='1')await (await import('./pptx-ui-print-reuse.mjs')).verifySlidePrintReuse(b);
  assert.equal((await b.status()).revision,run.printRevision);assert.equal(b.sha(readFileSync(b.path)),run.source);
  run.checks.push('visible, hidden, notes and handouts verified by sheet number, source page, placeholder, and finalized PDF count');
}

function mediaObserver() {
  const events=[],players=[],samples=[];
  const now=()=>performance.timeOrigin+performance.now();
  const key=el=>players.indexOf(el);
  const info=el=>({id:key(el),current:el.currentTime,paused:el.paused,connected:el.isConnected,ready:el.readyState,
    shape:el.closest('[data-presentation-shape]')?.dataset.presentationShape,
    src:Boolean(el.getAttribute('src')),kind:el.localName});
  const track=el=>el.textTracks[0]?.activeCues?.[0]?.text;
  const tick=el=>el.requestVideoFrameCallback((at,meta)=>{
    const audio=players.find(e=>e.isConnected&&e.localName==='audio'&&!e.paused);
    samples.push({at:now(),...info(el),mediaTime:meta.mediaTime,audioTime:audio?.currentTime,
      presented:meta.presentedFrames,expected:performance.timeOrigin+meta.expectedDisplayTime,caption:track(el)});
    if(el.isConnected)tick(el);
  });
  for(const type of ['loadstart','loadedmetadata','loadeddata','canplay','play','playing','pause','seeking','seeked','ended','emptied','error']){
    document.addEventListener(type,e=>{
      const el=e.target;
      if(!(el instanceof HTMLMediaElement)||!el.classList.contains('office-slide-media'))return;
      if(key(el)<0){players.push(el);if(el.localName==='video')tick(el)}
      events.push({at:now(),type,...info(el)});
    },true);
  }
  window.__slidePlayer={events,samples,stats:()=>players.map(info)};
}
async function mediaDeck(b){
  const {call,click,until,measure,run,now,frames,evaluate,ui,initial}=b;
  const shape=b.shape(1,'90'),video=shape+' video',seek=shape+' .office-slide-media-seek:not(:disabled)';
  const state=locator=>evaluate(`(()=>{const m=${ui(locator)};return m&&{t:m.currentTime,playing:!m.paused,
    caption:m.textTracks[0]?.activeCues?.[0]?.text,src:m.currentSrc.startsWith("blob:"),duration:m.duration}})()`);
  const point=async(selector,ratio)=>evaluate(`(()=>{const box=${ui(selector)}.getBoundingClientRect();
    return {x:box.left+box.width*${ratio},y:box.top+box.height/2}})()`);
  const mouse=(type,xy)=>call('Input.dispatchMouseEvent',{type,...xy,button:'left',clickCount:1,buttons:type==='mouseReleased'?0:1});
  const stats=()=>evaluate('window.__slidePlayer.stats()');
  run.sources=initial.slides[0].elements.filter(s=>['audio','video'].includes(s.type)).map(s=>({type:s.type,id:s.id,
    resource:s.resourceId,captions:s.mediaCaptions,playback:s.playback}));
  await evaluate('('+mediaObserver.toString()+')()');
  try{
    await measure('editor-media-load',async step=>{
      const xy=await point(shape,.18);
      await mouse('mousePressed',xy);await mouse('mouseReleased',xy);step.trigger=now();
      await b.shown(seek);step.metadata=now();
      await until(()=>evaluate('window.__slidePlayer.samples.length>0'),'decoded media frame',5000);
      step.state=await state(video);assert(step.state.src&&!step.state.playing&&step.state.duration>0);
    });
    for(const [label,playing] of [['play',true],['pause',false],['resume',true],['stop',false]]){
      await measure('editor-media-'+label,async step=>{
        step.from=(await state(video)).t;
        await click(button(playing?'播放预览':'暂停预览',shape));step.trigger=now();
        await until(async()=>{const s=await state(video);return s.playing===playing&&(!playing||s.t>step.from+.03)},label,3000);
        if(playing){
          step.firstVideoFrame=await until(()=>evaluate(`window.__slidePlayer.samples.find(sample=>
            sample.id===0&&sample.at>=${step.start}&&!sample.paused&&sample.mediaTime>${step.from})`),
            label+' decoded frame',2000);
        }
        step.position=(await state(video)).t;
      });
    }
    await measure('editor-media-seek',async step=>{
      await mouse('mousePressed',await point(seek,.2));await mouse('mouseMoved',await point(seek,.57));
      await mouse('mouseReleased',await point(seek,.57));step.trigger=now();
      step.state=await until(async()=>{const s=await state(video);return s.t/s.duration>.45&&s.t/s.duration<.7&&!s.playing&&s},'seeked',3000);
      step.firstVideoFrame=await until(()=>evaluate(`window.__slidePlayer.samples.find(sample=>
        sample.id===0&&sample.at>=${step.start}&&sample.paused&&Math.abs(sample.mediaTime-${step.state.t})<=.05)`),
        'seek target decoded while paused',2000);
      await frames();
    });
    await click(showTab);
    const player=id=>stage+' [data-presentation-shape="'+id+'"]';
    await measure('show-media',async step=>{
      await click(button('从头放映',ribbon));step.trigger=now();
      await b.shown(button('播放媒体',player('90')));step.ready=now();
      await click(button('播放媒体',player('90')));step.startVideo=now();
      if(b.key==='P101')await click(button('播放媒体',player('91')));
      step.audio=await until(async()=>{const a=await state(player('91')+' audio');return a?.playing&&a.t>0&&a},'soundtrack started',2600);
      step.video=await until(async()=>{const v=await state(player('90')+' video');return v?.playing&&v.t>0&&v.caption&&v},'video with native caption',2800);
      assert.equal(step.video.caption,'四号闸口可以通过。');assert(step.video.src&&step.audio.src);
      // currentTime can already be positive while the narration is seeking
      // to its authored trim start. Wait for actual playback and moving clocks.
      step.started=await until(()=>evaluate(`(()=>{
        const {events}=window.__slidePlayer;
        const audio=events.find(event=>event.shape==='91'&&event.type==='playing');
        const video=events.find(event=>event.shape==='90'&&event.type==='playing');
        return audio&&video&&{audio,video};
      })()`),'both media playing events',2800);
      const started=Math.max(step.started.audio.at,step.started.video.at);
      await until(()=>evaluate(`(()=>{
        const av=window.__slidePlayer.samples.filter(s=>s.shape==='90'&&s.audioTime>0&&s.at>=${started});
        return av.length>=3&&av.at(-1).audioTime>av[0].audioTime&&av.at(-1).mediaTime>av[0].mediaTime;
      })()`),'three advancing A/V samples after playback begins',1800);
      run.mediaStarted=started;
      step.captionFrame=await until(()=>evaluate(`window.__slidePlayer.samples.find(sample=>
        sample.shape==='90'&&!sample.paused&&sample.caption==='四号闸口可以通过。')`),
        'caption visible on a decoded frame',1600);
      step.before=await stats();
    });
    await measure('show-release-on-switch',async step=>{
      await click(button('下一页'));step.trigger=now();
      await until(()=>evaluate(ui(stage)+'.dataset.slideId==="257"'),'media slide left',1600);await frames();
      step.after=await stats();
      assert(step.after.every(e=>e.paused));
      assert(step.after.filter(e=>e.shape).every(e=>!e.src&&!e.ready));
      await until(async()=>(await stats()).filter(e=>e.shape).every(e=>!e.connected),'outgoing transition removed media elements',3000);
      step.detached=now();
    });
    await measure('show-release-on-exit',async step=>{
      await click(button('关闭'));step.trigger=now();await b.frameReady(1,run.initialRevision);
      step.after=await stats();assert(step.after.every(e=>e.paused));
      assert(step.after.filter(e=>e.shape).every(e=>!e.src&&!e.connected&&!e.ready));
    });
  }finally{
    run.media=await evaluate('(()=>{const {events,samples,stats}=window.__slidePlayer;return {events,samples,players:stats()}})()');
  }
  const av=run.media.samples.filter(s=>s.shape==='90'&&s.audioTime>0&&s.at>=run.mediaStarted);
  const offsets=av.map(s=>1000*(s.mediaTime-s.audioTime));
  run.media.firstAvMs=offsets[0];
  run.media.peakDriftMs=Math.max(...offsets.map(v=>Math.abs(v-offsets[0])));
  run.media.narration=run.sources.find(s=>s.type==='audio').playback.narration;
  assert.equal(run.media.narration,b.key==='P123');
  await b.go(2);await frames();
  await until(async()=>(await stats()).every(m=>!m.src&&!m.connected&&m.paused),'editor media released');
  run.media.afterNavigation=await stats();
  run.checks.push('local source, metadata, first video callback, pause, resume, seek, captions, A/V timing and released players');
}
async function cancelOpen(b){
  const {context,measure,frames,now,run,names,click,until,evaluate}=b;
  await context.toggleMax(false);await frames();
  const small=await openAdditional(b,names.P046);
  const original=(await b.ast()).slides.map(s=>s.id);
  await openAdditional(b,names.P115);
  const pages=await fetch(context.debugHttp+'/json/list').then(r=>r.json());
  const url=pages.find(p=>p.type==='page'&&p.url===context.host.address.url+'/')?.webSocketDebuggerUrl;
  assert(url);
  for(const phase of ['early','busy','mounted']){
    const file='pptx-cancel-'+phase+'.pptx';
    assert.equal(b.sha(readFileSync(join(context.project,file))),run.source);
    if(phase!=='early'){await click(tab(names.P115));await frames()}
    await measure('switch-while-opening',async step=>{
      const position=await evaluate('window.__pptxUiPerf.requests.length');
      const worker=new Worker(new URL('./pptx-ui-bench-cancel.mjs',import.meta.url),
        {workerData:{url,position,phase,file:'.file-row[aria-label="'+file+'"]',
          tab:{open:tab(file),target:'button.title[aria-label="'+small.name+'"]'}}});
      try{
        [step.input]=await once(worker,'message',{signal:AbortSignal.timeout(40000)});
      }finally{await worker.terminate()}
      step.open=await until(()=>evaluate('window.__pptxUiPerf.requests.slice('+position+').find(r=>r.action==="document.open"&&r.end)'),
        'completion of real open');
      await frames();await new Promise(resolve=>setTimeout(resolve,600));
      step.final=await b.id();step.correct=step.final===small.id;
      step.settled=now();step.mounted=await b.present(tab(file));
      const rec=context.host.runtime.store.read().documents?.find(d=>d.name===file);
      step.published=Boolean(rec);
      step.active=Boolean(rec&&activeSession(context,rec.id));
      step.cancel=await evaluate('window.__pptxUiPerf.requests.slice('+position+').find(r=>r.action==="document.cancelPptxOpen")');
      if(phase!=='mounted'){
        assert(step.input.pressed<step.open.end);
        if(process.env.MOKREW_UI_OUTPUT.endsWith('-after')&&process.env.MOKREW_UI_REQUIRE_CANCEL==='1'){
          assert.equal(step.cancel?.status,200,'host must acknowledge cancellation');
          assert.equal(step.cancel?.cancelled,true,'must interrupt an in-progress parse');
          assert.notEqual(step.open.status,200,'aborted document must not complete');
          assert.equal(step.published,false,'cancelled document registered in the store');
        }
      }else{
        assert.equal(step.open.status,200);
        assert.ok(step.published&&step.mounted&&step.active);
      }
      if(process.env.MOKREW_UI_OUTPUT.endsWith('-after')){
        await until(async()=>await b.id()===small.id,'return to requested document',2000);
        assert(step.correct);if(phase!=='mounted')assert(!step.active&&!step.mounted);
      }
      if(step.correct){
        const selected=await b.ast();assert.deepEqual(selected.slides.map(s=>s.id),original);
        await b.frameReady(1,(await b.status()).revision);step.usable=now();
      }
    },{phase});
  }
  run.checks.push('observed target while opening another tab and after the delayed response');
}
