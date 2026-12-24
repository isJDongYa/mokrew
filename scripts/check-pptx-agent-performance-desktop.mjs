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
// A-07 and A-10 use the actual editor tab and a local workspace grant.
// This measures the interval observed by the desktop driver, including IPC.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { existsSync,readFileSync,writeFileSync,mkdirSync } from 'node:fs';
import { join } from 'node:path';

const fixture='pptx-01-operations-briefing.pptx';
const external='pptx-02-shapes-groups-and-layering.pptx';
export const agentBenchFixtures=[fixture,external];
const hash=value=>createHash('sha256').update(value).digest('hex');
const now=()=>performance.now();
const save='.office-quick-actions button[aria-label="保存"]';
const conflict='.pptx-save-conflict[open]';
const picker='.path-picker[open]';
const surface='.document-body .slide-surface[data-document-page="1"]:not([hidden])';

export async function checkAgentBenchmarkDesktop(context){
  const {tree,host,project,activeDocument,openOffice,resize,hit,mouseClick,evaluate,ui,until,passed,savedChecklistSamples}=context;
  const path=join(project,fixture),source=readFileSync(path),replacement=readFileSync(join(project,external));
  const workspace=host.runtime.snapshot().workspaces.find(item=>item.path===project);
  assert(workspace);
  const result={build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),fixture,input:hash(source),external:hash(replacement),
    actions:[],checks:{},rssStart:process.memoryUsage.rss(),rssPeak:process.memoryUsage.rss()};
  const record=(action,since,values={})=>{
    result.actions.push({action,ms:now()-since,...values});
    result.rssPeak=Math.max(result.rssPeak,process.memoryUsage.rss());
  };
  const flush=()=>{
    if(savedChecklistSamples){
      mkdirSync(savedChecklistSamples,{recursive:true});
      writeFileSync(join(savedChecklistSamples,'agent-desktop.json'),JSON.stringify(result,null,2)+'\n');
    }
  };
  const wait=async(selector,label)=>until(()=>evaluate('Boolean('+ui(selector)+')'),label);
  try{
    await resize(1680,1000);
    await openOffice(fixture,surface);
    // The ordinary file-tree editor is a shared UI tab. Keep it isolated and
    // verify rejection, then restore a separately authorized document tab
    // through the regular workbench persistence and page-load paths.
    const shared=await activeDocument();
    const owner=await until(async()=>(await host.runtime.dispatch('workbench.list')).find(i=>
      i.kind==='editors'&&i.value.files.some(t=>t.resource===shared)),'file tree tab owner');
    const homeWorkspace=owner.workspaceId;
    assert.equal(owner.slot,'home:'+homeWorkspace);
    const scope={workspace:workspace.id,homeWorkspace};
    const rejected=now();
    await assert.rejects(()=>host.runtime.dispatch('tool.invoke',{...scope,name:'document_read',input:{
      id:shared,pptx:{scope:'slide',page:1}}}),/Agent 会话/u);
    record('reject-shared-tab',rejected);
    const scoped=await host.runtime.dispatch('document.open',{...scope,path});
    assert.notEqual(scoped.id,shared);
    const slot=owner.slot;

    const tab={type:'document',resource:scoped.id,name:fixture,path,workspaceId:workspace.id,homeWorkspaceId:homeWorkspace};
    await host.runtime.dispatch('workbench.save',{kind:'editors',slot,workspace:homeWorkspace,value:{files:[...owner.value.files,tab]}});
    // A real tab restore must follow initial navigation. Reloading a still
    // loading BrowserWindow can reject Electron's first loadURL promise and
    // tear down the desktop before the measured actions have even started.
    await until(()=>evaluate('document.readyState==="complete"&&performance.getEntriesByType("navigation")[0]?.loadEventEnd>0'),
      'initial workbench navigation to finish');
    await evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
    await context.call('Page.reload');
    await until(async()=>{try{return await activeDocument()===scoped.id&&await evaluate('Boolean('+ui(surface)+')')}catch{return false}},
      'restore the authorized native document tab from the test workspace');
    result.checks.sharedRejected=true;
    await hit('enter native PPTX editing','.document-mode[aria-label="编辑"]');
    const id=await activeDocument(),status=()=>host.runtime.dispatch('document.status',{...scope,id});
    assert.equal(id,scoped.id);
    const tool=async(name,args,expectConflict=false)=>{
      const started=now();
      let reply;
      try{reply=await host.runtime.dispatch('tool.invoke',{...scope,name,input:{id,...args}})}
      catch(error){
        if(!expectConflict)throw error;
        assert.equal((error.cause??error).code,'pptx-save-conflict');
        assert.match((error.cause??error).message,/磁盘|外部/u);
        record(name,started,{ok:false,reason:'pptx-save-conflict'});return;
      }
      const invoked=now();
      if(reply.detailResource)reply=JSON.parse(host.runtime.resources.bytes(reply.detailResource).toString());
      record(name,started,{invoke:invoked-started,replyBytes:Buffer.byteLength(reply.text),ok:reply.ok});
      if(expectConflict){
        assert(!reply.ok);assert.match(reply.text,/磁盘|外部/u);return;
      }
      assert.equal(reply.ok,true,reply.text.slice(0,240));
      return JSON.parse(reply.text);
    };
    const first=()=>tool('document_read',{pptx:{scope:'slide',page:1}});
    const original=await first();
    assert.equal(original.document.id,id);assert.equal(original.document.readSource,'live');
    assert(!original.content.pptx.slide.hidden);
    const frameObservation=process.env.MOKREW_PPTX_AGENT_FRAME_OBSERVATION==='1';
    result.observation=frameObservation?'status-5ms-and-frame':'default-80ms';
    const hideButton='.document-ribbon:not([hidden]) [aria-label="隐藏幻灯片"]';
    const begin=now();
    let clickTime;
    if(frameObservation){
      // Split the same wait + click used by hit() to distinguish mode
      // activation from the time to publish an actual manual edit.
      await wait(hideButton,'hide the first page in the current AST');
      clickTime=now();
      await evaluate(ui(hideButton)+'.click()');
    }else await hit('hide the first page in the current AST',hideButton);
    if(frameObservation){
      while(!(await status()).dirty){
        if(now()-begin>=10000)throw Error('Manual edit was not published');
        await new Promise(resolve=>setTimeout(resolve,5));
      }
    }else await until(async()=>(await status()).dirty,'manual edit published');
    record('manual-to-dirty',begin);
    const manual=await first();
    record('manual-to-agent',begin,{revision:manual.document.revision});
    if(clickTime!==undefined){
      const ready=clickTime-begin;
      const elapsed=result.actions.at(-1).ms;
      assert(ready>=0&&ready<=elapsed);
      result.actions.push({action:'manual-control-ready',ms:ready},
        {action:'manual-click-to-agent',ms:elapsed-ready,revision:manual.document.revision});
    }
    assert(manual.content.pptx.slide.hidden);assert.notEqual(manual.content.snapshot,original.content.snapshot);
    assert.deepEqual(readFileSync(path),source);
    const started=now();
    const changed=await tool('document_edit',{revision:manual.document.revision,requestId:'live-color',command:{
      kind:'presentation.setSlideBackground',slideId:manual.content.pptx.slide.slideId,background:{color:'#B9D4E3'}}});
    assert.equal(changed.revision,manual.document.revision+1);
    record('agent-to-receipt',started,{revision:changed.revision});
    const painted='Boolean('+ui(surface)+' && getComputedStyle('+ui(surface)+').backgroundColor === "rgb(185, 212, 227)")';
    if(frameObservation){
      const visible=await evaluate('new Promise(resolve=>{const start=performance.now();function poll(){'+
        'if('+painted+')return resolve(true);if(performance.now()-start>=10000)return resolve(false);'+
        'requestAnimationFrame(poll)}poll()})');
      assert(visible,'Actual page color was not observed');
      record('agent-to-color-observed',started);
    }else await until(()=>evaluate(painted),'actual page repaint for the same open document');
    await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
    record('agent-to-painted',started);
    assert.equal(await activeDocument(),id);assert.deepEqual(readFileSync(path),source);
    result.checks.live=true;
    if(process.env.MOKREW_PPTX_AGENT_WATCH==='1'){
      const {checkPptxAgentWatch}=await import('./pptx-agent-watch.mjs');
      try{await checkPptxAgentWatch(context,{result,id,first,tool,changed,surface})}
      finally{
        result.checks.diskAfter=hash(readFileSync(path));
        result.checks.sameTab=await activeDocument().catch(()=>undefined)===id;
      }
      assert(result.checks.sameTab);assert.equal(result.checks.diskAfter,result.input);
      result.ok=true;passed('A-07-watch');return;
    }
    writeFileSync(path,replacement);
    await tool('document_save',{revision:changed.revision},true);
    assert.deepEqual(readFileSync(path),replacement);assert((await status()).dirty);
    const attempt=now();
    await mouseClick(save);await wait(conflict,'show the local conflict dialog');record('show-conflict',attempt);
    assert.deepEqual(readFileSync(path),replacement);
    const cancel=now();
    await mouseClick(conflict+' button[aria-label="取消"]');
    await until(()=>evaluate('!'+ui(conflict)),'cancel without writing');record('cancel',cancel);
    assert((await status()).dirty);assert.deepEqual(readFileSync(path),replacement);
    const choose=now();
    await hit('retry save',save);await wait(conflict,'same conflict after cancel');
    await hit('explicitly request a new copy',conflict+' button[aria-label="另存演示文稿草稿"]');
    await wait(picker+' .path-picker-accept:not(:disabled)','new path available');
    record('select-copy',choose);
    const name=await evaluate(ui(picker+' .path-picker-details input')+'.value');
    assert.equal(name,fixture.replace('.pptx','-draft.pptx'));
    const destination=join(project,name);
    assert(!existsSync(destination));
    const confirm=now();
    await mouseClick(picker+' .path-picker-accept:not(:disabled)');
    await until(async()=>existsSync(destination)&&(await status()).path===destination&&!(await status()).dirty,'copy saved');
    record('confirm-to-save',confirm);
    assert.deepEqual(readFileSync(path),replacement);
    const saved=await tool('document_read',{id:undefined,path:destination,pptx:{scope:'slide',page:1}});
    assert.equal(saved.document.readSource,'saved');
    assert.equal(saved.content.pptx.slide.hidden,true);
    assert.equal(saved.content.pptx.slide.authoredBackground.fill.color,'#B9D4E3');
    const output=readFileSync(destination);
    Object.assign(result.checks,{conflict:true,cancel:true,saved:hash(output),bytes:output.length});
    result.ok=true;
    passed('A-07','A-10');
  }finally{flush()}
}
