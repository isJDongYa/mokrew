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
// Opt-in A-07 correctness check only. Delay one genuine read response without
// changing a request, a response, a DOM node, or the user's draft.
import assert from 'node:assert/strict';
import {once} from 'node:events';
import {setTimeout as sleep} from 'node:timers/promises';

export async function checkPptxAgentWatch(context,{result,id,first,tool,changed,surface}){
  const {debugHttp,evaluate,ui,host}=context;
  result.watchPhase=process.env.MOKREW_PPTX_AGENT_WATCH_PHASE||'preview';
  assert(['preview','status','restore','draft','draft-pending'].includes(result.watchPhase));
  const statusOnly=result.watchPhase==='status';
  const restore=result.watchPhase==='restore';
  const pendingDraft=result.watchPhase==='draft-pending';
  const draft=result.watchPhase==='draft'||pendingDraft;
  const expected=changed.revision+(pendingDraft?1:2);
  const trace=result.watch=[];
  const start=performance.now();
  const log=(phase,extra={})=>trace.push({ms:performance.now()-start,phase,...extra});
  const state=()=>evaluate('(()=>{const e='+ui(surface)+'; const root=e?.closest("[data-preview-document-revision]");'+
    'return {color:e&&getComputedStyle(e).backgroundColor,current:root?.dataset.currentDocumentRevision,'+
    'preview:root?.dataset.previewDocumentRevision,ast:root?.dataset.currentAstRevision,previewAst:root?.dataset.previewAstRevision}})()');
  const frames=()=>evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  const control=await first();
  const {slideId,hidden}=control.content.pptx.slide;
  assert(hidden);assert.equal(control.document.revision,changed.revision);
  // Let unrelated startup work settle before the isolated notifications.
  await sleep(2500);log('control',await state());
  const page=(await fetch(debugHttp+'/json/list').then(r=>r.json())).find(p=>p.type==='page'&&p.url===host.address.url+'/');
  assert(page);
  const socket=new WebSocket(page.webSocketDebuggerUrl);
  await once(socket,'open',{signal:AbortSignal.timeout(3000)});
  const calls=new Map();
  let count=0,held,failure,snapshots=0,heldSnapshots;
  const call=(method,params)=>new Promise((resolve,reject)=>{
    const id=++count;
    const timer=setTimeout(()=>{calls.delete(id);reject(Error('No reply for '+method))},3000);
    calls.set(id,msg=>{clearTimeout(timer);msg.error?reject(Error(msg.error.message)):resolve(msg.result)});
    socket.send(JSON.stringify({id,method,params}));
  });
  const wait=async(ready,label,timeout=3000)=>{
    const at=performance.now();
    while(!ready()){
      if(failure)throw failure;
      assert(performance.now()-at<timeout,label);
      await sleep(10);
    }
  };
  const resume=requestId=>call('Fetch.continueRequest',{requestId});
  const paused=async({requestId,request,responseStatusCode})=>{
    const {action,args}=JSON.parse(request.postData||'{}');
    if(responseStatusCode===200&&action==='document.status'&&args.id===id){
      const body=await call('Fetch.getResponseBody',{requestId});
      const {result:status}=JSON.parse(body.base64Encoded?Buffer.from(body.body,'base64').toString():body.body);
      const finalCheck=!('keepDraft' in args)&&!('checkSource' in args);
      log('status',{revision:status.revision,ast:status.astRevision,finalCheck});
      const match=pendingDraft?!finalCheck&&status.revision===expected:
        !draft&&finalCheck!==statusOnly&&status.revision===changed.revision+(statusOnly||restore?0:1);
      if(!held&&match){
        held=requestId;
        heldSnapshots=snapshots;
        return;
      }
    }
    await resume(requestId);
    if(action==='runtime.snapshot'){snapshots++;log('snapshot',{snapshots})}
  };
  socket.addEventListener('message',event=>{
    const msg=JSON.parse(event.data);
    if(msg.id){calls.get(msg.id)?.(msg);calls.delete(msg.id)}
    else if(msg.method==='Fetch.requestPaused')paused(msg.params).catch(error=>{failure=error});
  });
  const write=async(revision,color)=>{
    const answer=await tool('document_edit',{revision,requestId:'watch-'+revision,command:{
      kind:'presentation.setSlideBackground',slideId,background:{color}}});
    assert.equal(answer.revision,revision+1);
    log('receipt',{revision:answer.revision,color});
  };
  try{
    await call('Fetch.enable',{patterns:[{urlPattern:host.address.url+'/api/action',requestStage:'Response'}]});
    const key=async(key,windowsVirtualKeyCode)=>{
      for(const type of ['keyDown','keyUp'])await context.call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode});
    };
    const editor=ui(surface+' [data-slide-shape="2"] [data-slide-inline-editor]');
    const hasDraft=()=>evaluate('document.activeElement==='+editor+'&&'+editor+'?.textContent.includes("A07-draft")');
    if(draft){
      await evaluate(ui(surface+' [data-slide-shape="2"]')+'.focus({preventScroll:true})');
      await key('F2',113);
      await context.until(()=>evaluate('document.activeElement==='+editor),'enter the P046 title inline');
      await context.call('Input.insertText',{text:'A07-draft'});
      assert(await hasDraft());
      // The F2 selection can produce its own unrelated status request.
      // Finish that exchange before timing the editor-close boundary.
      if(pendingDraft)await sleep(500);
    }else if(restore)await context.call('Page.reload');
    else if(statusOnly){
      // An unrelated event triggers the editor's ordinary status check on
      // the unchanged, active slide. Do not navigate to the new session.
      const workspace=host.runtime.snapshot().workspaces.find(item=>item.path===context.project);
      await host.runtime.dispatch('session.new',{name:'A07 local status control',workspace:workspace.id});
    }else await write(changed.revision,'#DEEABC');
    if(!draft)await wait(()=>held,'missing status response for the first update',restore?12000:3000);
    const whileHeld=async(revision,color)=>{
      const initial=snapshots;
      await write(revision,color);
      await wait(()=>snapshots>initial,'new snapshot not observed during the first refresh');
      await frames();await sleep(120);
    };
    if(!pendingDraft&&(statusOnly||restore||draft))await whileHeld(changed.revision,'#DEEABC');
    await whileHeld(expected-1,'#DDAAFF');
    if(pendingDraft){
      await wait(()=>held,'missing status response while typing');
      assert.equal(heldSnapshots,snapshots,'another snapshot arrived while the editor status was delayed');
    }
    log('before-release',await state());
    const released=trace.length;
    if(draft){
      assert(await hasDraft(),'remote edit must preserve the active draft and focus');
      result.checks.draftRetained=true;
      await key('Escape',27);
      await context.until(()=>evaluate('!'+editor),'cancel the draft without committing it');
    }
    if(held)await resume(held);
    log('released');
    let prior,painted,at=performance.now();
    do{
      const view=await state();
      if(JSON.stringify(view)!==prior){log('view',view);prior=JSON.stringify(view)}
      painted=view.color==='rgb(221, 170, 255)'&&Number(view.preview)===expected
        &&view.current===view.preview&&view.ast!==undefined&&view.ast===view.previewAst;
      if(painted)break;
      await sleep(20);
    }while(performance.now()-at<2000);
    await sleep(250);
    const idle=await state();
    log('idle',idle);
    if(failure)throw failure;
    const live=await first();
    log('read',{revision:live.document.revision,color:live.content.pptx.slide.authoredBackground.fill.color});
    assert.equal(live.document.revision,expected);
    assert.equal(live.content.pptx.slide.authoredBackground.fill.color,'#DDAAFF');
    assert(live.content.pptx.slide.hidden);
    assert(!JSON.stringify(live.content.pptx.slide).includes('A07-draft'));
    assert(painted,'Latest live AST did not reach the active slide');
    assert.equal(idle.preview,String(live.document.revision));
    assert.equal(idle.color,'rgb(221, 170, 255)');
    const followup=trace.slice(released);
    assert(!followup.some(row=>row.phase==='snapshot'),'unrelated refresh could mask a missed notification');
    assert.deepEqual(followup.filter(row=>row.phase==='status').map(row=>[row.revision,row.finalCheck]),
      [[live.document.revision,false],[live.document.revision,true]],'expect one coalesced check and one preview validation');
    result.checks.watch=true;
  }finally{
    try{await call('Fetch.disable')}finally{socket.close()}
  }
}
