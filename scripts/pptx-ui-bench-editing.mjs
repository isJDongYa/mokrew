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
import {spawn} from 'node:child_process';
import {once} from 'node:events';
import {Worker} from 'node:worker_threads';
import {createInterface} from 'node:readline';
import {readFileSync} from 'node:fs';

async function composition(b,original){
  const {context:{desktopPid},measure,until,evaluate,call,run,enter,readInput,frames,select,save,verifyDisk,reopen}=b;
  assert.ok(run.visible);
  await enter('f2');await select(0);
  const transcript=run.ime=[];
  const driver=spawn(process.env.MOKREW_PPTX_NATIVE_IME_HELPER,[String(desktopPid)],{stdio:['pipe','pipe','inherit']});
  const stopped=once(driver,'exit');
  const lines=createInterface({input:driver.stdout});
  lines.on('line',line=>transcript.push(line));
  const send=async name=>measure('native-'+name,async step=>{
    await call('Page.bringToFront');await until(()=>evaluate('document.hasFocus()'),'target app focus',3000);
    const offset=transcript.length;
    driver.stdin.write(name+'\n');step.sent=b.now();
    await until(()=>transcript.slice(offset).includes('done '+name),'native '+name,4000);
    step.ack=b.now();await frames();
    step.text=await readInput();
    return step.text;
  });
  try{
    await until(()=>transcript.find(line=>line.startsWith('ready ')),'pinyin ready',6000);
    let current=await send('compose');
    if(!current.includes('zhong')){await send('cancel');current=await send('compose')}
    assert.ok(current.includes('zhong'),current);
    await send('windows');
    assert.ok(transcript.some(line=>line.startsWith('windows ')&&line!=='windows []'),'candidate window');
    const erased=await send('backspace');
    assert.ok(erased.includes('zhong')&&erased.length<current.length);
    assert.equal(await send('cancel'),original);
    assert.equal((await b.status()).revision,run.initialRevision);
    for(let i=1;i<=2;i++){
      await send('compose');
      assert.equal(await send('confirm'),'中文'.repeat(i)+original);
    }
    const expected='中文中文'+original;
    await save('button');
    const events=await evaluate('window.__pptxUiPerf.events.filter(e=>e.kind.startsWith("composition"))');
    // EditContext delivers native compositionupdate marks. The text component
    // mirrors compositionend to the DOM after applying the final accepted mark.
    const ends=events.filter(e=>e.kind==='compositionend');
    assert.deepEqual(ends.slice(-3).map(e=>e.composition),['','中文','中文']);
    const marks=events.filter(e=>e.kind==='compositionupdate'&&e.trusted);
    assert.deepEqual(marks.filter(e=>e.composition===''||e.composition==='中文').slice(-3).map(e=>e.composition),['','中文','中文']);
    assert.ok(marks.filter(e=>e.composition==='zhong wen').length>=3);
    await verifyDisk(expected);await reopen(expected);
    run.checks.push('real candidate window, backspace, cancel, two trusted commits, immediate direct save');
  }finally{
    driver.stdin.end('stop\n');
    const [code]=await stopped;
    lines.close();
    assert.equal(code,0,JSON.stringify(transcript));
    assert.equal(transcript.find(line=>line.startsWith('ready '))?.slice(6),transcript.find(line=>line.startsWith('restored '))?.slice(9));
  }
}

async function selection(b,original){
  const {enter,measure,evaluate,ui,editor,call,now,frames,run,until,inputText,readInput,commit,save,verifyDisk,reopen}=b;
  await enter('f2');
  // Measure actual replacements of the command groups, independently of
  // selectionchange firing frequency and polling in the desktop driver.
  await evaluate(`(()=>{
    const track=document.querySelector('.document-ribbon:not([hidden]) .office-group-track');
    if(!track)throw Error('missing ribbon command groups');
    const root=${ui(editor)};
    const log=window.__selectionRefresh={changes:[],groups:[],released:[],tools:[],releaseEvents:[]};
    const time=()=>performance.timeOrigin+performance.now();
    const onChange=()=>{if(document.activeElement===root)log.changes.push(time())};
    const onRelease=e=>{
      log.released.push(time());
      log.releaseEvents.push(performance.timeOrigin+e.timeStamp);
    };
    const popups=new MutationObserver(records=>{
      for(const record of records)for(const node of record.addedNodes){
        if(node.nodeType!==1||!node.classList.contains('overlay-layer'))continue;
        const panel=node.querySelector('.office-slide-quick-tools');
        if(panel?.style.visibility==='visible'){
          const item={at:time(),focused:document.activeElement===root};
          log.tools.push(item);
          requestAnimationFrame(()=>{
            if(panel.isConnected&&panel.getClientRects().length&&panel.style.visibility==='visible')item.frame=time();
          });
        }
      }
    });
    popups.observe(document.body,{childList:true,subtree:true});
    const pressed=event=>{log.pointerId=event.pointerId};
    const observer=new MutationObserver(records=>{
      for(const record of records)if(record.addedNodes.length)log.groups.push(time());
    });
    document.addEventListener('selectionchange',onChange);
    window.addEventListener('pointerup',onRelease,true);
    window.addEventListener('pointerdown',pressed,true);
    observer.observe(track,{childList:true});
    log.stop=()=>{popups.disconnect();observer.disconnect();document.removeEventListener('selectionchange',onChange);
      window.removeEventListener('pointerup',onRelease,true);window.removeEventListener('pointerdown',pressed,true)};
  })()`);
  const position=offset=>evaluate(`(()=>{
    const root=${ui(editor)};
    const walk=document.createTreeWalker(root,NodeFilter.SHOW_TEXT);
    let i=${offset},node;
    while(node=walk.nextNode()){
      if(i>node.length){i-=node.length;continue}
      const r=document.createRange();
      r.setStart(node,i);r.setEnd(node,i);
      const rect=r.getBoundingClientRect();
      for(const k of [.5,.25,.75,.15,.85]){
        const x=rect.x+(i===0?2:i===node.length?-1:0),y=rect.y+rect.height*k;
        if(root.contains(document.elementFromPoint(x,y)))return {x,y};
      }
      throw new Error('no unobscured point at '+i);
    }
    throw new Error('unavailable offset '+i);
  })()`);
  const selection=()=>evaluate(`(()=>{
    const root=${ui(editor)},selection=getSelection(),range=document.createRange();
    range.selectNodeContents(root);range.setEnd(selection.focusNode,selection.focusOffset);
    return {offset:range.toString().length,selected:selection.toString(),focused:document.activeElement===root,
      ribbon:document.querySelector('.document-ribbon [role=tab][aria-selected=true]')?.getAttribute('aria-label')};
  })()`);
  const mouse=(type,at)=>call('Input.dispatchMouseEvent',{type,...at,button:'left',buttons:type==='mouseReleased'?0:1,clickCount:1});
  const n=original.length;
  const profile=process.env.MOKREW_UI_RANGE_PROFILE==='1';
  const metrics=async()=>Object.fromEntries((await call('Performance.getMetrics')).metrics.map(m=>[m.name,m.value]));
  for(const [a,z] of [[0,0],[Math.floor(n/2),Math.floor(n/2)],[n,n],[0,5],[n,4],[2,n-2]]){
    const from=await position(a),to=await position(z);
    await measure(a===z?'caret':'selectRange',async step=>{
      const initial=profile?await metrics():null;
      step.hit=await evaluate('(()=>{const p=document.caretPositionFromPoint('+from.x+','+from.y+');return {target:document.elementFromPoint('+from.x+','+from.y+')?.outerHTML.slice(0,160),offset:p?.offset,text:p?.offsetNode?.textContent?.slice(0,50)}})()');
      await call('Input.dispatchMouseEvent',{type:'mouseMoved',...from});
      await mouse('mousePressed',from);step.pressed=now();
      if(a!==z)for(let i=1;i<=5;i++){
        await mouse('mouseMoved',{x:from.x+(to.x-from.x)*i/5,y:from.y+(to.y-from.y)*i/5});
      }
      if(a!==z&&b.scenario==='selection'&&process.env.MOKREW_UI_RANGE_IMMEDIATE==='1'){
        step.immediateRelease=true;
      }else if(a===z||b.scenario!=='selectionAbort')await frames();
      else{
        step.interruption=a===0?'pointercancel':a===n?'blur':'keyboard';
        assert.equal(await evaluate('Boolean(document.querySelector(".office-slide-quick-tools")?.getClientRects().length)'),false);
        step.interrupted=now();
        if(a===0)await evaluate('window.dispatchEvent(new PointerEvent("pointercancel",{pointerId:window.__selectionRefresh.pointerId}))');
        else if(a===n)await evaluate('window.dispatchEvent(new Event("blur"))');
        else for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'Shift',code:'ShiftLeft',windowsVirtualKeyCode:16});
        await frames();
      }
      await mouse('mouseReleased',to);step.released=now();
      await frames();const state=step.selection=await selection();
      const events=await evaluate('({changes:window.__selectionRefresh.changes,groups:window.__selectionRefresh.groups,released:window.__selectionRefresh.released.at(-1),releaseEvent:window.__selectionRefresh.releaseEvents.at(-1),tools:window.__selectionRefresh.tools})');
      step.rangeChanges=events.changes.filter(t=>t>=step.start);
      step.ribbonRenders=events.groups.filter(t=>t>=step.start);
      step.pointerUp=events.released;
      assert.ok(step.pointerUp>=step.start&&step.pointerUp<=step.released+1);
      step.beforeRelease=step.ribbonRenders.filter(t=>t<step.pointerUp).length;
      if(step.interruption)assert.ok(step.ribbonRenders.some(t=>t>=step.interrupted&&t<step.pointerUp),step.interruption+' flushes formatting controls');
      assert.ok(state.ribbon,'the active ribbon survives the range change');
      assert.ok(state.focused);assert.equal(state.offset,z);
      assert.equal(state.selected,original.slice(Math.min(a,z),Math.max(a,z)));
      if(initial){
        step.feedback=now();
        step.quickTools=await evaluate('Boolean(document.querySelector(".office-slide-quick-tools")?.getClientRects().length)');
        const last=await metrics();
        step.work={};
        for(const key of ['TaskDuration','ScriptDuration','LayoutDuration','RecalcStyleDuration','LayoutCount','RecalcStyleCount']){
          const value=last[key]-initial[key];
          assert.ok(Number.isFinite(value)&&value>=0,key);
          step.work[key]=key.endsWith('Duration')?value*1000:value;
        }
        assert.ok(step.rangeChanges.length,'selection change events');
        step.toSelection=step.rangeChanges[0]-step.start;
        step.toFeedback=step.feedback-step.start;
        step.toCommands=step.ribbonRenders.at(-1)-step.start;
        if(!step.interruption){
          assert.equal(step.quickTools,a!==z,'mini toolbar follows the released selection');
          step.releaseEvent=events.releaseEvent;
          step.mounts=events.tools.filter(t=>t.at>=step.start);
          if(a!==z){
            const visible=step.mounts.find(t=>t.frame>=t.at&&t.focused&&t.at>=step.releaseEvent);
            assert.ok(visible,'released selection exposes a focused mini toolbar by a frame');
            step.releaseToTools=visible.at-step.releaseEvent;
            step.releaseToFrame=visible.frame-step.releaseEvent;
          }else assert.equal(step.mounts.length,0);
        }
      }
    },{a,z,from,to});
  }
  await evaluate('window.__selectionRefresh.stop();delete window.__selectionRefresh');
  const expected=original.slice(0,2)+'定位'+original.slice(-2);
  await inputText('定位');assert.equal(await readInput(),expected);
  await commit('replace selected range',expected);await save('button');await verifyDisk(expected);await reopen(expected);
  run.checks.push('first, middle and last offsets, forward/backward range and saved replacement');
}

export async function editSession(b){
  const {context:{toggleMax,openOffice},run,scenario,initial,shapeId,fieldText,enter,select,type,commit,save,verifyDisk,reopen,
    status,ast,click,frames,measure,now,quick,shown,until,present,ui,id,name,names,canvas,path,sha,edit,readOnly,keypress}=b;
  const text=deck=>fieldText(deck.slides[0].elements.find(s=>s.id===shapeId));
  const original=text(initial);
  const tab=file=>'.tab button.title[aria-label="'+file+'"]';
  const other=names.P052;
  if(scenario==='ime')return composition(b,original);
  if(scenario==='selection'||scenario==='selectionAbort')return selection(b,original);
  if(scenario==='switch'||scenario==='close')await toggleMax(false);
  if(scenario==='switch'){
    await openOffice(other,canvas(1));run.otherId=await id();
    await toggleMax(false);await click(tab(name));await shown(readOnly);
    await until(async()=>await id()===run.documentId,'reactivate original');
  }
  let current=original;
  const draft=async marker=>{
    await enter('f2');await select(0);await type(marker);current=marker+current;
    assert.equal(await b.readInput(),current);
  };
  if(scenario==='lifecycle'){
    const ids=[];
    const windows=run.windows=[];
    const {call,evaluate,context:{mousePoint}}=b;
    const pane='.office-nav:not([hidden])';
    const thumb=n=>pane+' [data-slide-number="'+n+'"]';
    const scroll=()=>evaluate(ui(pane)+'.scrollTop');
    async function wheel(round,direction,n){
      const point=await mousePoint(pane);
      const bounds=await evaluate(`(()=>{
        const pane=${ui(pane)},target=${ui(thumb(n))}.getBoundingClientRect();
        return {top:pane.scrollTop,height:pane.clientHeight,max:pane.scrollHeight-pane.clientHeight,
          center:target.top+target.height/2-pane.getBoundingClientRect().top,eventIndex:window.__pptxUiPerf.events.length};
      })()`);
      const down=direction==='down';
      const deltaY=down?Math.min(bounds.max-bounds.top,Math.max(64,Math.round(bounds.center-bounds.height/3))):-Math.ceil(bounds.top+1);
      assert.ok(down?deltaY>0:bounds.top>0,'navigator has room to scroll '+direction);
      await measure('scroll',async step=>{
        await call('Input.dispatchMouseEvent',{type:'mouseWheel',...point,deltaX:0,deltaY});
        step.dispatched=now();
        await until(async()=>down?(await scroll())>bounds.top:(await scroll())===0,'wheel '+direction,5000);
        step.moved=now();
        await frames();
        step.to=await scroll();
        assert.ok(down?step.to>bounds.top:step.to===0);
        step.wheel=await evaluate('window.__pptxUiPerf.events.slice('+bounds.eventIndex+').find(e=>e.kind==="wheel"&&e.trusted)?.at');
        assert.ok(Number.isFinite(step.wheel),'trusted wheel event');
      },{round,direction,n,point,deltaY,top:bounds.top,max:bounds.max});
    }
    // The shared click helper calls scrollIntoView. Require a real pointer hit
    // at the position reached by the wheel, without repositioning the target.
    async function choose(round,n){
      const expected=initial.slides[n-1].id;
      await measure('changePage',async step=>{
        const point=step.point=await mousePoint(thumb(n));
        step.hit=await evaluate('document.elementFromPoint('+point.x+','+point.y+')?.closest("[data-slide-number]")?.dataset.slideId');
        assert.equal(step.hit,expected);
        for(const type of ['mousePressed','mouseReleased'])
          await call('Input.dispatchMouseEvent',{type,...point,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
        step.clicked=now();
        await shown(canvas(n));
        await until(()=>evaluate(ui(thumb(n))+'?.getAttribute("aria-current")==="page"&&'+ui(canvas(n))+'?.dataset.slideId==='+JSON.stringify(expected)),'active thumbnail and page '+n,6000);
        await frames();
        step.scene=await evaluate(ui(canvas(n))+'.dataset.slideId');
        assert.equal(step.scene,expected);
      },{round,n,expected});
    }
    const sample=async()=>{
      const metrics=(await call('Performance.getMetrics')).metrics;
      const resources=Object.fromEntries(metrics.filter(item=>['Documents','Nodes','JSEventListeners','JSHeapUsedSize','LayoutCount','TaskDuration'].includes(item.name)).map(item=>[item.name,item.value]));
      const live=[];
      for(const doc of ids)try{await b.context.host.runtime.dispatch('document.status',{id:doc});live.push(doc)}
      catch(error){assert.match(String(error),/文档会话已关闭/u)}
      const timers=await evaluate('window.__pptxActiveTimers()');
      return {at:now(),resources,live,timers};
    };
    for(let i=0;i<5;i++){
      const start=now(),first=run.steps.length,documentId=await id();
      ids.push(documentId);
      await shown(thumb(4));await frames();
      if(await scroll()>0)await wheel(i,'reset',1);
      await wheel(i,'down',4);await choose(i,4);
      if(await scroll()===0)await wheel(i,'down',4);
      await wheel(i,'up',1);await choose(i,1);
      const prior=current;
      await draft('k');await commit('round '+i,current);
      for(const [command,expected] of [['撤销',prior],['重做',current]])await measure(command==='撤销'?'undo':'redo',async()=>{
        await click(quick(command));
        await until(async()=>text(await ast())===expected,'history '+command,5000);
        await frames();
      });
      await save('button');await verifyDisk(current);await reopen(current);
      const reopenedId=await id();
      assert.ok(!ids.includes(reopenedId));
      assert.equal((await status()).dirty,false);
      const active=await sample();
      const segments=run.steps.slice(first).map(({label,start,end,ms})=>({label,start,end,ms}));
      const slowest=segments.reduce((a,b)=>a.ms>=b.ms?a:b);
      // Keep the no-input interval out of the latency distribution. Both ends
      // use the same epoch as the external process-tree RSS samples.
      const idleStart=now();
      await new Promise(resolve=>setTimeout(resolve,800));await frames();
      const idle=await sample();
      idle.start=idleStart;idle.end=idle.at;
      idle.delta={heapBytes:idle.resources.JSHeapUsedSize-active.resources.JSHeapUsedSize,timers:idle.timers.length-active.timers.length};
      windows.push({start,end:active.at,round:i,key:run.key,documentId,reopenedId,saved:run.saved,segments,slowest,...active,idle});
      assert.deepEqual(active.live,[]);assert.deepEqual(idle.live,[]);
      assert.equal(await id(),reopenedId);
      if(i<4){await click(edit);await shown(readOnly)}
    }
    run.checks.push('five trusted wheel trips, thumbnail hits and canvas IDs, saved revisions and old handles after explicit discard and idle');
    return;
  }
  await draft('a');
  if(scenario==='switch'){
    await measure('switchAway',async step=>{
      await click(tab(other));step.clicked=now();await until(async()=>await id()===run.otherId,'other active');await frames();
    });
    assert.equal(sha(readFileSync(path)),run.source);
    await measure('switchBack',async()=>{
      await click(tab(name));await until(async()=>await id()===run.documentId,'initial active');await frames();
    });
    assert.equal(text(await ast()),current);
    await draft('b');await save('button');await verifyDisk(current);await toggleMax(true);await reopen(current);return;
  }
  if(scenario==='close'){
    const dialog='.editor-close-dialog[open]',close=tab(name)+' ~ .tab-close';
    const choice=which=>dialog+' button[aria-label="'+which+'"]:not(:disabled)';
    const prompt=async()=>measure('closePrompt',async step=>{
      await click(close);step.clicked=now();await shown(choice('保存并关闭'));await frames();
    });
    await prompt();
    assert.equal(text(await ast()),current);
    await measure('cancelClose',async()=>{
      await click(choice('取消'));await until(async()=>!await present(dialog),'close cancelled');await frames();
    });
    assert.equal(sha(readFileSync(path)),run.source);
    assert.ok((await status()).dirty);
    await draft('b');await prompt();
    await measure('saveClose',async step=>{
      await click(choice('保存并关闭'));step.confirmed=now();
      await until(async()=>{
        if(!step.readable&&sha(readFileSync(path))!==run.source)step.readable=now();
        return step.readable&&!await present(tab(name));
      },'file replaced and tab gone');await frames();
    });
    await verifyDisk(current);
    await b.context.host.runtime.dispatch('document.discard',{id:run.documentId});
    await measure('reopen',async()=>{await openOffice(name,canvas(1));await frames()});
    assert.equal(text(await ast()),current);assert.notEqual(await id(),run.documentId);
    if(await present(edit))await click(edit);await shown(readOnly);
    await draft('c');await keypress('Escape',27);return;
  }
  if(scenario==='dense'){
    let captured;
    await commit('A',current);
    await b.evaluate(ui(b.owner)+'.focus({preventScroll:true})');
    await measure('denseSave',async step=>{
      const pages=await fetch(b.context.debugHttp+'/json/list').then(r=>r.json());
      const url=pages.find(p=>p.type==='page'&&p.url===b.context.host.address.url+'/')?.webSocketDebuggerUrl;
      assert.ok(url);
      const worker=new Worker(new URL('./pptx-ui-bench-keyboard.mjs',import.meta.url),{workerData:{url,path}});
      try{
        const [{marks,writes,revisions,cadence,firstObserved}]=await once(worker,'message',{signal:AbortSignal.timeout(19000)});
        captured=revisions;step.cadence=cadence;step.firstObserved=firstObserved;
        step.keys=marks;step.writes=writes;step.enterSent=marks[2].at;step.textSent=marks[4].at;
        step.saveSent=marks[6].at;step.delivered=marks[7].reply;
      }finally{await worker.terminate()}
      await frames();
      await until(async()=>{
        if(await b.evaluate('Boolean(document.querySelector(".slide-activity-status:not([hidden])"))'))return false;
        const v=await status();return !v.dirty&&v.revision>run.initialRevision;
      },'final clean state',28000);
      const log=await b.evaluate('window.__pptxUiPerf');
      const saves=log.requests.filter(r=>r.action==='document.save');
      const nextInput=log.events.find(e=>e.kind==='keydown'&&e.key==='b'&&e.at>saves[0]?.at);
      run.overlap={count:saves.length,sentDuringFirst:step.textSent>saves[0]?.at&&step.saveSent<saves[0]?.end,
        queuedMs:nextInput?.at-step.textSent,firstReturned:saves[0]?.end,input:nextInput?.at,
        deliveredDuringFirst:nextInput?.at<saves[0]?.end};
    });
    // F2 restores the insertion point after the first committed character.
    const expected='ab'+original;
    const stored=await verifyDisk();
    run.actual=text(stored);
    run.versions=[];
    for(const bytes of captured){
      const deck=await b.readSavedBytes(bytes);
      run.versions.push({sha:sha(bytes),text:text(deck)});
    }
    await reopen(expected);
    assert.equal(run.actual,expected);
    assert.ok(run.overlap.sentDuringFirst,'no concurrent save issued');
    assert.equal(run.overlap.count,2);
    assert.deepEqual(run.versions.map(v=>v.text),['a'+original,expected]);
    assert.equal(run.versions[1].sha,run.saved);
    run.checks.push('independent disk snapshots confirm both saved revisions and the final active file');
    assert.ok(run.overlap.deliveredDuringFirst,'second keystroke queued until after first save');
    return;
  }
  throw new Error('Unknown editor scenario '+scenario);
}
