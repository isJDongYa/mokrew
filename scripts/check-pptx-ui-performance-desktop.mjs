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
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync,copyFileSync,statSync} from 'node:fs';
import {join} from 'node:path';
import {pathToFileURL} from 'node:url';
import {setTimeout as wait} from 'node:timers/promises';
import {checkPresentationWrite} from './pptx-ui-saves.mjs';
import {commitSlideText,selectSlideText} from './check-pptx-text-input.mjs';

const [scenario,key]=(process.env.MOKREW_UI_BENCH_CASE??'text:P046').split(':');
const names={
  P046:'pptx-01-operations-briefing.pptx',P047:'pptx-02-shapes-groups-and-layering.pptx',
  P052:'pptx-07-tables-and-charts.pptx',P063:'pptx-17-master-layout-design.pptx',
  P070:'pptx-23-picture-editing-and-shared-assets.pptx',P082:'pptx-35-picture-native-glow-shadow-reflection.pptx',
  P094:'pptx-47-transition-directions-and-morph.pptx',P101:'pptx-55-audio-video-captions.pptx',
  P103:'pptx-57-handout-paper-slide-fields-and-notes.pptx',
  P095:'pptx-48-timing-contexts-and-transition-gallery.pptx',P102:'pptx-56-native-background-picture-and-pattern.pptx',
  P115:'pptx-70-large-composite-geometry.pptx',P123:'pptx-78-narration-and-saved-timings.pptx',
  P130:'pptx-85-nested-connected-drawing-groups.pptx',
  P131:'pptx-86-cross-group-connector-frames.pptx',B300:'pptx-55-audio-video-captions.pptx',
  B30:'pptx-55-audio-video-captions.pptx',B100:'pptx-55-audio-video-captions.pptx',
};
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const now=()=>performance.timeOrigin+performance.now();
const out=process.env.MOKREW_UI_OUTPUT;
const name=key.startsWith('B')?'pptx-bench-'+key.slice(1)+'.pptx':names[key];
export const uiPerformanceFixtures=[...new Set([names[key],
  ...(scenario==='queueSwitch'?[names.P052]:[]),
  ...(['renderSwitch','renderClose','renderCancel'].includes(scenario)?[names.P115,names.P046]:[]),...(['switch','close','lifecycle'].includes(scenario)?[names.P052]:[]),
  ...(['picture','rich'].includes(scenario)?['pptx-55-replacement-poster.png']:[])])];
export function prepareUiPerformance(project) {
  if(scenario==='renderCancel')for(const phase of ['early','busy','mounted'])
    copyFileSync(process.env.MOKREW_UI_B300,join(project,'pptx-cancel-'+phase+'.pptx'));
  if(key.startsWith('B'))copyFileSync(process.env['MOKREW_UI_'+key],join(project,name));
}

// Attach time stamps to rendering and real RPC requests. Never synthesize a
// response, gate a request, or edit a document through the diagnostic channel.
function instrumentWindowTimers(){
  const pending=new Map();
  for(const kind of ['Timeout','Interval']){
    const schedule=window['set'+kind].bind(window),cancel=window['clear'+kind].bind(window);
    window['set'+kind]=(callback,delay,...args)=>{
      if(typeof callback!=='function')return schedule(callback,delay,...args);
      const id=schedule(function(...values){
        if(kind==='Timeout')pending.delete(id);
        return callback.apply(this,values);
      },delay,...args);
      pending.set(id,{kind,delay,at:performance.timeOrigin+performance.now()});
      return id;
    };
    window['clear'+kind]=id=>{pending.delete(Number(id));return cancel(id)};
  }
  window.__pptxActiveTimers=()=>[...pending.values()];
}

function installObserver(trackTyping,trackReleases){
  const events=[],frames=[],requests=[],tasks=[];
  const stamp=()=>performance.timeOrigin+performance.now();
  const log=(kind,fields={})=>events.push({at:stamp(),kind,...fields});
  let last='';
  function frame(){
    const t=stamp();
    frames.push(t);
    window.__pptxUiPerf?.pasteFrame?.(t);
    const page=document.querySelector('.document-body .slide-surface[data-document-page]:not([hidden])');
    const state=[page?.dataset.documentPage,page?.dataset.documentRevision,
      !!document.querySelector('.tab[data-active=true] .tab-dirty:not([hidden])'),
      !!document.querySelector('[data-slide-inline-editor]'),document.activeElement?.tagName];
    const token=state.join('.');
    if(token!==last){log('surface',{state});last=token}
    requestAnimationFrame(frame);
  }
  requestAnimationFrame(frame);
  addEventListener('selectionchange',()=>{if(document.activeElement?.closest('[data-slide-inline-editor]'))log('caret',{offset:getSelection()?.focusOffset})},true);
  for(const kind of ['keydown','keyup','compositionstart','compositionupdate','compositionend','beforeinput','input','paste','pointerdown','pointerup','wheel'])
    addEventListener(kind,e=>{
      const point={type:e.inputType,key:e.key,length:e.data?.length,composing:e.isComposing,trusted:e.isTrusted,
        composition:kind.startsWith('composition')?e.data:undefined};
      log(kind,point);
      if(trackTyping && kind==='beforeinput' && e.inputType==='insertText'){
        const root=e.target.closest('[data-slide-inline-editor]');
        const run=root?.querySelector('[data-slide-text-offset="0"]');
        const node=run?.firstChild;
        const start=stamp();
        if(root && node instanceof Text)requestAnimationFrame(()=>{
          const selection=getSelection();
          const current=root.querySelector('[data-slide-text-offset="0"]');
          log('typedFrame',{start,reused:current?.firstChild===node,offset:selection?.focusOffset,
            length:current?.textContent.length,recordedLength:Number(current?.dataset.slideTextLength),
            collapsed:selection?.isCollapsed,inRun:current?.contains(selection?.focusNode)});
        });
      }
      if(kind==='input'||kind==='beforeinput')requestAnimationFrame(()=>requestAnimationFrame(()=>log('inputFrame',point)));
    },true);
  if(PerformanceObserver.supportedEntryTypes.includes('longtask')){
    new PerformanceObserver(list=>{for(const task of list.getEntries())
      tasks.push({start:task.startTime+performance.timeOrigin,duration:task.duration})}).observe({type:'longtask'});
  }
  const fetch=window.fetch;
  window.fetch=function(url,init){
    let data;
    if(typeof init?.body==='string'&&init.body.length<1000000){
      try{data=JSON.parse(init.body)}catch{}
    }
    const request=data?.action&&{at:stamp(),action:data.action,command:data.args?.command?.kind,revision:data.args?.revision};
    if(request?.action==='document.preview'&&data.args?.view==='slide-clipboard'){
      request.view='slide-clipboard';
      request.phase=data.args.token===undefined?'capture':'resolve';
    }
    if(request?.action==='document.command'&&['undo','redo'].includes(data.args?.direction))
      request.direction=data.args.direction;
    if(request?.action==='document.releasePptxEditor')request.document=data.args?.id;
    const result=fetch.call(this,url,init);
    if(request){
      requests.push(request);
      result.then(reply=>{
        request.end=stamp();request.status=reply.status;
        if(trackReleases&&request.action==='document.releasePptxEditor'){
          void reply.clone().json().then(body=>{request.released=body.result?.released??null},()=>{request.released=null});
        }
        if(request.action==='document.cancelPptxOpen'){
          void reply.clone().json().then(body=>{request.cancelled=body.result?.cancelled===true},()=>{request.cancelled=false});
        }
      },()=>{request.end=stamp();request.error=true});
    }
    return result;
  };
  window.__pptxUiPerf={events,frames,requests,tasks};
}

const canvas=n=>'.document-body .slide-surface[data-document-page="'+n+'"]:not([hidden])';
const editor='[data-slide-inline-editor]';
const shape=(n,id)=>canvas(n)+' [data-slide-shape="'+id+'"]';
const dirty='.tab[data-active=true] .tab-dirty:not([hidden])';
const edit='.document-mode[aria-label="编辑"]';
const readOnly='.document-mode[aria-label="只读"]:not([aria-busy])';
const quick=label=>'.office-quick-actions button[aria-label="'+label+'"]:not(:disabled)';
const fieldText=shape=>shape?.textBody?.paragraphs.map(p=>p.runs.map(r=>r.text).join('')).join('\n');
const saveFile=(file,data)=>writeFileSync(join(out,file),JSON.stringify(data,null,2)+'\n');

export async function checkPptxUiPerformance(context){
  const {evaluate,call,project,desktopLaunchTime,visibleDesktop,activeDocument,host,toggleMax,
    resize,ui,tree,mousePoint,reopenSavedOffice}=context;
  const path=join(project,name),input=readFileSync(path);
  const run={scenario,key,name,source:sha(input),sourceBytes:input.length,visible:visibleDesktop,steps:[],checks:[],started:desktopLaunchTime,
    startupMs:now()-desktopLaunchTime};
  const steps=run.steps;
  const present=selector=>evaluate('Boolean('+ui(selector)+'?.getClientRects().length)');
  const until=async(condition,description,timeout=30000)=>{
    const start=now();
    do{
      const value=await condition();
      if(value)return value;
      await wait(12);
    }while(now()-start<timeout);
    throw new Error('Timed out waiting for '+description);
  };
  const shown=selector=>until(()=>present(selector),selector,selector.includes('.slide-surface')?20000:6000);
  const frames=()=>evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(()=>r(true))))');
  async function measure(label,action,props={}){
    const step={label,start:now(),...props};steps.push(step);
    try{const result=await action(step);step.ok=true;return result}
    finally{step.end=now();step.ms=step.end-step.start}
  }
  const keypress=async(key,windowsVirtualKeyCode,modifiers=0,code=key)=>{
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key,code,windowsVirtualKeyCode,modifiers});
  };
  async function click(selector,count=1,button='left'){
    await shown(selector);
    if(selector.startsWith('.document-ribbon')&&selector.includes(' button[aria-label=')){
      const group=await evaluate(`(()=>{
        const button=${ui(selector)},slot=button.closest('[data-office-group="compact"],[data-office-group="hidden"]');
        const label=slot?.querySelector('.office-group-trigger')?.getAttribute('aria-label');
        if(label&&!button.matches('.office-group-trigger'))return {label,mode:slot.dataset.officeGroup};
      })()`);
      if(group){
        const name='[aria-label='+JSON.stringify(group.label)+']';
        if(group.mode==='hidden'){
          await click('.document-ribbon:not([hidden]) .office-group-overflow:not([hidden])');
          await click('[role=menuitem]'+name);
        }else await click('.document-ribbon:not([hidden]) .office-group-trigger'+name);
        selector=selector.replace('.document-ribbon:not([hidden])','.office-group-popup');
        await shown(selector);await frames();
      }
    }
    await evaluate(ui(selector)+'.scrollIntoView({block:"nearest",inline:"nearest"})');
    if(selector.startsWith('.document-ribbon'))await frames();
    const point=count===2&&selector===owner?await evaluate(`(()=>{
      const shape=${ui(owner)};
      const glyph=shape.querySelector('[data-slide-text-offset]')?.firstChild;
      const range=document.createRange();
      if(glyph?.length){range.setStart(glyph,0);range.setEnd(glyph,1)}
      const r=glyph?.length?range.getBoundingClientRect():shape.getBoundingClientRect();
      const x=r.x+r.width/2,y=r.y+r.height/2;
      if(!document.elementFromPoint(x,y)?.closest('.slide-surface'))throw new Error('Not a slide point');
      return {x,y};
    })()`):await mousePoint(selector).catch(async error=>{
      if(!selector.startsWith('.document-ribbon')||button!=='left'||count!==1)throw error;
      const point=await evaluate(`(()=>{
        const node=${ui(selector)},box=node.getBoundingClientRect();
        for(const u of [.12,.88,.5])for(const v of [.2,.55,.88]){
          const x=box.x+box.width*u,y=box.y+box.height*v;
          if(node.contains(document.elementFromPoint(x,y)))return {x,y};
        }
      })()`);
      if(point)return point;
      throw error;
    });
    for(let clickCount=1;clickCount<=count;clickCount++)for(const type of ['mousePressed','mouseReleased'])
      await call('Input.dispatchMouseEvent',{type,...point,button,buttons:type==='mousePressed'?(button==='left'?1:2):0,clickCount});
  }
  const id=()=>activeDocument();
  const status=async()=>host.runtime.dispatch('document.status',{id:await id()});
  const ast=async()=> (await host.runtime.dispatch('document.preview',{id:await id(),view:'workbench'})).content.presentation;
  const inputText=text=>call('Input.insertText',{text});
  const readInput=()=>evaluate('('+ui(editor)+'?.value??'+ui(editor)+'?.innerText??"")');
  const frameReady=async(n,revision)=>{
    await until(()=>evaluate(ui(canvas(n))+'?.dataset.documentRevision==='+JSON.stringify(String(revision))),'slide revision '+revision);
    await frames();
  };
  const screenshot=async file=>{
    const {data}=await call('Page.captureScreenshot',{format:'png'});
    const bytes=Buffer.from(data,'base64');writeFileSync(join(out,file),bytes);
    return {file,sha256:sha(bytes),width:bytes.readUInt32BE(16),height:bytes.readUInt32BE(20)};
  };
  const open=async()=>{
    const file='.file-row[aria-label="'+name+'"]';
    await shown(file);
    await measure('open',async step=>{
      await click(file);step.clicked=now();
      await shown(canvas(1));step.mounted=now();
      await evaluate('document.fonts.ready.then(()=>true)');await frames();
    });
    if(visibleDesktop){
      run.firstScreen=await screenshot('first-screen.png');
      assert.equal(await evaluate('document.visibilityState'),'visible');
    }
    await measure('maximize',async()=>{await toggleMax(true);await until(()=>evaluate('document.querySelectorAll(".dock").length===1'),'maximized');await frames()});
    await measure('editMode',async()=>{if(await present(edit))await click(edit);await shown(readOnly);await frames()});
    run.window=await evaluate('({width:innerWidth,height:innerHeight,devicePixelRatio,visibility:document.visibilityState,scale:visualViewport.scale,fonts:document.fonts.status,userAgent:navigator.userAgent})');
    const baseline=await ast();
    run.pages=baseline.slides.length;
    run.shapeCount=baseline.slides.reduce((sum,s)=>sum+s.elements.length,0);
    run.initialRevision=(await status()).revision;
    run.documentId=await id();
    return baseline;
  };
  const go=async n=>measure('changePage',async step=>{
    await click('.office-nav [data-slide-number="'+n+'"]');step.clicked=now();await shown(canvas(n));await frames();
  },{n});
  const page=key==='P115'?3:1,shapeId='2',owner=shape(page,shapeId);
  const enter=async mode=>{
    const before=await status();
    await frameReady(page,before.revision);
    await shown(owner);
    await measure('enter-'+mode,async step=>{
      if(mode==='double')await click(owner,2);
      else {
        await evaluate(ui(owner)+'.focus({preventScroll:true})');step.focused=now();
        await keypress(mode==='enter'?'Enter':'F2',mode==='enter'?13:113);
      }
      await until(()=>evaluate('document.activeElement === '+ui(owner+' '+editor)+' && !!document.activeElement'),'inline text focus',4500);
      step.focusedEditor=now();await frames();
      step.font=await evaluate('getComputedStyle('+ui(editor)+').fontFamily');
    });
  };
  const select=async(start=0,end=start)=>evaluate(selectSlideText(ui(editor),start,end));
  const type=async text=>{
    for(const char of text){
      await measure('input',async step=>{
        const before=await readInput();step.sent=now();
        if(/^[a-z]$/iu.test(char)){
          const code='Key'+char.toUpperCase(),vk=char.toUpperCase().charCodeAt(0);
          await call('Input.dispatchKeyEvent',{type:'keyDown',key:char,code,text:char,windowsVirtualKeyCode:vk});
          await call('Input.dispatchKeyEvent',{type:'keyUp',key:char,code,windowsVirtualKeyCode:vk});
        }else await inputText(char);
        const after=await readInput();step.reflected=now();
        assert.equal(after.length,before.length+char.length);
        step.caret=await evaluate('getSelection()?.focusOffset');await frames();
      },{char});
    }
  };
  const commit=async(mark,expected)=>{
    const prior=await status();
    await measure('commit',async step=>{
      await commitSlideText({call});step.requested=now();
      const state=await until(async()=>{const current=await status();return current.dirty&&current.revision>prior.revision&&current},'committed revision');
      step.revision=state.revision;step.committed=now();
      await frameReady(page,state.revision);
    },{mark});
    if(expected)assert.equal(fieldText((await ast()).slides[page-1].elements.find(s=>s.id===shapeId)),expected);
  };
  async function save(route,label='save') {
    const hasDraft=await present(editor);
    if(!hasDraft)await shown(dirty);
    const prior=statSync(path,{bigint:true}),before=await status();
    await measure(label,async step=>{
      step.sent=now();
      if(route==='shortcut')await keypress('s',83,4,'KeyS');
      else await click(quick('保存'));
      step.dispatched=now();
      await until(async()=>{
        if(!step.fileReadable) {
          const current=statSync(path,{bigint:true});
          if(current.mtimeNs!==prior.mtimeNs || current.ino!==prior.ino){const bytes=readFileSync(path);if(bytes.length>0)step.fileReadable=now()}
        }
        if(step.fileReadable&&!step.iconCleared && !(await present(dirty)))step.iconCleared=now();
        return step.fileReadable&&step.iconCleared;
      },'file replacement and clean UI',45000);
      const state=await status();
      assert.equal(state.dirty,false);step.savedRevision=state.revision;
      await frames();
    },{route,priorRevision:before.revision,hasDraft});
    run.saved=sha(readFileSync(path));
  }
  const releasesEditor=readFileSync(join(tree,'node_modules/@mokrew/growth.documents/growth.json'),'utf8')
    .includes('"document.releasePptxEditor"');
  const reopen=async(expected,number=page)=>{
    const old=await id();
    await measure('reopen',async step=>{
      // Closing a saved tab first publishes the editor list. Do not delete
      // the session under the still pending release request in a cold reopen.
      await reopenSavedOffice(name,canvas(number),releasesEditor?async closed=>{
        assert.equal(closed,old);
        step.removed=now();
        const release=await until(()=>evaluate('window.__pptxUiPerf.requests.find(r=>r.action==="document.releasePptxEditor"&&r.document==='+JSON.stringify(old)+'&&r.end'+
          (scenario==='lifecycle'?'&&r.released!==undefined':'')+')'),'closed presentation editor release');
        step.release=release;
        assert.equal(release.status,200);
        if(scenario==='lifecycle')assert.equal(typeof release.released,'boolean');
        step.discard=now();
      }:undefined);
      await frames();
    });
    assert.notEqual(await id(),old);
    const deck=await ast();
    if(expected)assert.equal(fieldText(deck.slides[number-1].elements.find(s=>s.id===shapeId)),expected);
    run.coldRevision=(await status()).revision;
    run.coldId=await id();run.checks.push('new session and saved content');
    return deck;
  };
  const readSavedBytes=async bytes=>{
    const {createPptxDocumentSession}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
    const cold=createPptxDocumentSession(path,bytes);
    try{return cold.ast().presentation}finally{cold.close()}
  };
  const verifyDisk=async(expected,number=page)=>{
    const bytes=readFileSync(path);
    writeFileSync(join(out,'saved.pptx'),bytes);
    const deck=await readSavedBytes(bytes);
    if(expected)assert.equal(fieldText(deck.slides[number-1].elements.find(s=>s.id===shapeId)),expected);
    run.saved=sha(bytes);
    run.checks.push('disk session read');
    return deck;
  };
  const text=async initial=>{
    if(page!==1)await go(page);
    const item=initial.slides[page-1].elements.find(s=>s.id===shapeId);
    const original=fieldText(item);
    assert.ok(original?.length);
    run.target={slide:initial.slides[page-1].id,shapeId,page,initial:original};
    await enter(scenario==='enter'?'enter':scenario==='double'?'double':'f2');
    await select(0);
    const marker='qa中文xy';
    await type(marker);
    assert.equal((await readInput()).trimEnd(),(marker+original).trimEnd());
    run.inputOk=true;
    const expected=marker+original;
    if(!['live','shortcut','dense'].includes(scenario))await commit('typed',expected);
    await save(scenario==='shortcut'?'shortcut':'button');
    await enter('f2');
    await select(0);await type('r');
    assert.ok((await readInput()).startsWith('r'+expected));
    await keypress('Escape',27);
    await until(async()=>!(await present(editor)),'cancel verification character');
    await verifyDisk(expected);
    await reopen(expected);
  };
  try{
    await call('Performance.enable');
    if(scenario==='lifecycle')await evaluate('('+instrumentWindowTimers.toString()+')()');
    await evaluate('('+installObserver.toString()+')('+(scenario==='text')+','+(scenario==='lifecycle')+')');
    if(!visibleDesktop)await resize(1536,960);
    else await call('Page.bringToFront');
    await frames();run.initialHeap=await call('Runtime.getHeapUsage');
    const emptyLaunch=process.env.MOKREW_UI_NO_LAUNCH_FILE==='1';
    const launchTabs=()=>evaluate(`(()=>{
      const titles=Array.from(document.querySelectorAll('.tab button.title'));
      return {appTabs:titles.filter(t=>t.title===${JSON.stringify(tree)}).length,
        fileTabs:document.querySelectorAll('[data-window=editor] [data-file-tab]').length,
        documents:document.querySelectorAll('.tab[data-document-id]').length,
        editorMounted:Boolean(document.querySelector('[data-window=editor]'))};
    })()`);
    if(emptyLaunch||process.env.MOKREW_UI_SAVE_REOPEN_PROBE==='1'){
      run.launch={emptyLaunch,start:await launchTabs()};
      if(emptyLaunch)assert.deepEqual(run.launch.start,{appTabs:0,fileTabs:0,documents:0,editorMounted:false});
    }
    const initial=await open();
    if(run.launch){
      run.launch.opened=await launchTabs();
      if(emptyLaunch)assert.deepEqual(run.launch.opened,{appTabs:0,fileTabs:1,documents:1,editorMounted:true});
    }
    if(['text','enter','double','live','shortcut'].includes(scenario))await text(initial);
    else {
      const bench={context,run,scenario,key,input,path,name,names,initial,editor,owner,page,shapeId,shape,canvas,quick,fieldText,
        observe:()=>evaluate('('+installObserver.toString()+')()'),
        shown,present,measure,until,frames,now,click,evaluate,call,ui,id,status,ast,frameReady,select,go,enter,readInput,
        inputText,type,commit,keypress,save,verifyDisk,readSavedBytes,reopen,dirty,readOnly,edit,sha,screenshot};
      if(scenario.startsWith('queue'))await (await import('./pptx-ui-bench-queue.mjs')).saveQueue(bench);
      else if(scenario==='saveContinuity')await (await import('./pptx-ui-bench-save-continuity.mjs')).checkContinuity(bench);
      else if(['menu','scroll','reorder'].includes(scenario))await (await import('./pptx-ui-bench-navigator.mjs')).navigate(bench);
      else if(['selection','selectionAbort','switch','close','lifecycle','dense','ime'].includes(scenario))await (await import('./pptx-ui-bench-editing.mjs')).editSession(bench);
      else if(['copy','as','nativeAs','paste','rich','recovery'].includes(scenario))await (await import('./pptx-ui-bench-transfer.mjs')).transfer(bench);
      else if(['table','picture','effect','layout','background','rehearse','drag'].includes(scenario))await (await import('./pptx-ui-bench-content.mjs')).content(bench);
      else if(scenario.startsWith('render'))await (await import('./pptx-ui-bench-render.mjs')).renderScenario(bench);
      else throw new Error('Unknown benchmark '+scenario);
    }
    run.ok=true;
  }catch(e){
    run.ok=false;run.error=e.message;
    run.failure=await evaluate('({focused:document.activeElement?.outerHTML?.slice(0,210),notice:document.querySelector("#notice")?.innerText,editor:document.querySelector("[data-slide-inline-editor]")?.innerText?.slice(0,120)})').catch(()=>null);
    await screenshot('failed.png').catch(()=>{});
    throw e;
  }finally{
    run.end=now();
    run.heap=await call('Runtime.getHeapUsage').catch(()=>null);
    // Keep forced collection out of all timed runs and operational checks.
    if(run.ok && scenario==='text' && process.env.MOKREW_UI_TEXT_RETENTION==='1'){
      const retained=async()=>({heap:await call('Runtime.getHeapUsage'),dom:await call('Memory.getDOMCounters')});
      run.retention={before:await retained()};
      await call('HeapProfiler.collectGarbage');
      await frames();
      run.retention.after=await retained();
    }
    const trace=await evaluate('window.__pptxUiPerf').catch(()=>null);
    if(trace){
      saveFile('trace.json',trace);
      const intervals=trace.frames.slice(1).map((v,i)=>v-trace.frames[i]);
      run.frames={count:trace.frames.length,maxMs:Math.max(...intervals),above50:intervals.filter(v=>v>50).length};
      run.requests=trace.requests.filter(r=>['document.save','document.command'].includes(r.action));
    }
    try {
      if(run.ok) run.writeProof=checkPresentationWrite(run,trace,input,out,process.env.MOKREW_PPTX_SAVE_REFERENCE);
    } catch(error) {
      run.ok=false;
      run.error=error.message;
      throw error;
    } finally {
      saveFile('result.json',run);
    }
  }
}
