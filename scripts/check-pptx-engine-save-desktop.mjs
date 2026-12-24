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
// C-05 and C-06. A fresh desktop opens its own file-tree copy for each route.
// Record the same transaction through the actual publication and a second edit.
import assert from 'node:assert/strict';
import {createHash,randomUUID} from 'node:crypto';
import {readFileSync,writeFileSync,existsSync} from 'node:fs';
import {join} from 'node:path';
import {pathToFileURL} from 'node:url';
import {observePptxSave} from './pptx-save-probes.mjs';
const source='pptx-70-large-composite-geometry.pptx';
export const saveInputs=[source];
const sheet='.document-body .slide-surface[data-document-page="1"]:not([hidden])';
const thumb='.office-nav:not([hidden]) [data-slide-number="1"]';
const picker='dialog.path-picker[open]';
const confirm='.pptx-replace-target[open]';
const accept=picker+' .path-picker-accept:not(:disabled)';
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');

export async function checkEngineSave(context){
  const {host,ui,tree,project,resize,activeDocument,openOffice,call,evaluate,until,mousePoint,
    mouseClick,valueOf,passed,savedChecklistSamples}=context;
  const mode=process.env.MOKREW_PPTX_SAVE_ROUTE??'inplace';
  assert.ok(['inplace','fresh','replace'].includes(mode));
  const filename=mode==='inplace'?source:'test-'+mode+'.pptx';
  const path=join(project,source),target=join(project,filename);
  const original=readFileSync(path);
  if(mode==='replace')writeFileSync(target,original,{flag:'wx'});
  if(mode==='fresh')assert.ok(!existsSync(target));
  const report={mode,transaction:randomUUID(),stages:[],source:sha(original),
    lock:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim()};
  const visible=s=>evaluate('Boolean('+ui(s)+'?.getClientRects().length)');
  const click=async s=>{await until(()=>visible(s),s);await mouseClick(s)};
  const frames=()=>evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  await resize(1650,960);
  await openOffice(source,sheet);
  const id=await activeDocument();
  const status=()=>host.runtime.dispatch('document.status',{id});
  const ast=async()=>(await host.runtime.dispatch('document.preview',{id,view:'workbench'})).content.presentation;
  const frame=async revision=>{
    await until(()=>evaluate(ui(sheet)+'?.dataset.documentRevision==='+JSON.stringify(String(revision))),'paint revision '+revision);
    await frames();
  };
  const change=async hidden=>{
    const prior=await status();
    const point=await mousePoint(thumb);
    for(const type of ['mousePressed','mouseReleased'])
      await call('Input.dispatchMouseEvent',{type,...point,button:'right',buttons:type==='mousePressed'?2:0,clickCount:1});
    await click('[role=menuitem][aria-label="'+(hidden?'':'取消')+'隐藏幻灯片"]:not(:disabled)');
    const result=await until(async()=>{
      const state=await status();
      return state.revision>prior.revision && state;
    },'commit visibility change');
    assert.equal(result.revision,prior.revision+1);
    await frame(result.revision);
    return result;
  };
  await click('.document-mode[aria-label="编辑"]');
  await until(()=>visible('.document-mode[aria-label="只读"]:not([aria-busy])'),'editing');
  await frames();
  const originalSlide=(await ast()).slides[0];
  assert.ok(!originalSlide.hidden);
  const edited=await change(true);
  report.revision=edited.revision;
  assert.ok(edited.dirty && (await ast()).slides[0].hidden);
  let action='.office-quick-actions button[aria-label="保存"]:not(:disabled)';
  if(mode!=='inplace'){
    await click('.document-ribbon:not([hidden]) .office-file-menu');
    await click('[role=menuitem][aria-label="'+(mode==='fresh'?'另存为':'保存演示文稿副本')+'"]');
    const field=picker+' .path-picker-details input[type=text]';
    await until(()=>visible(field),'name entry');
    await valueOf(field,filename);
    action=accept;
    if(mode==='replace'){
      await click(accept);
      action=confirm+' button[aria-label="替换"]';
      await until(()=>visible(action),'replace only the selected fixture copy');
      assert.equal(sha(readFileSync(target)),report.source);
    }
  }
  const service=host.runtime.tree.startById('mokrew.documents');
  await frames();
  await until(()=>visible(action),'enabled save action');
  const t0=performance.now(),elapsed=()=>performance.now()-t0;
  const probe=observePptxSave(service,target,report,t0);
  try{
    await mouseClick(action);
    report.clickReturned=elapsed();
    await until(async()=>{
      if(!report.readable&&existsSync(target)){
        const bytes=readFileSync(target);
        if(sha(bytes)!==report.source){report.readable=elapsed();report.saved=sha(bytes);}
      }
      const updated=await status();
      if(!report.readable||updated.dirty!==(mode==='replace')||updated.path!==(mode==='fresh'?target:path))return false;
      if(await visible(picker)||await visible(confirm))return false;
      return mode==='replace'||!await visible('.tab[data-active=true] .tab-dirty:not([hidden])');
    },'saved revision on disk and desktop feedback');
    report.feedback=elapsed();
    await frame((await status()).revision);
    report.painted=elapsed();
  }finally{
    probe.close();
    report.peakHost=process.resourceUsage().maxRSS*1024;
    report.memory=process.memoryUsage();
    if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'save-probe.json'),JSON.stringify(report,null,2)+'\n');
  }
  assert.equal(await activeDocument(),id);
  const stages=report.stages.map(v=>v.name);
  for(const stage of ['serializePackage','stage-write','fsync'])assert.ok(stages.includes(stage),stage);
  assert.ok(stages.includes('linkSync')||stages.includes('renameSync'));
  const serviceStage=mode==='replace'?'service-copyPresentationFile':'service-save';
  assert.equal(stages.filter(name=>name===serviceStage).length,1);
  const transaction=report.stages.find(item=>item.name===serviceStage);
  assert.ok(transaction.end<=report.feedback);
  if(mode!=='fresh')assert.ok(stages.includes('disk-version')&&stages.includes('pre-publish'));
  if(mode==='replace'){
    assert.ok(stages.includes('validate'));
    assert.ok(!stages.includes('acceptSaved'));
  }else{
    assert.ok(stages.includes('acceptSaved'));
    assert.ok(stages.includes('assertSaveRevision'));
  }
  const beforeNext=await status();
  report.nextBegin=elapsed();
  const next=await change(false);
  report.nextEdit=elapsed();
  assert.equal(next.revision,beforeNext.revision+1);
  assert.ok(!(await ast()).slides[0].hidden);
  assert.equal(sha(readFileSync(target)),report.saved);
  if(mode!=='inplace')assert.equal(sha(readFileSync(path)),report.source);
  const {createPptxDocumentSession}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  report.reopenBegin=elapsed();
  const fresh=createPptxDocumentSession(target,readFileSync(target));
  try{
    const page=fresh.preview({view:'pptx-agent-ast',selector:{scope:'slide',page:1}});
    report.reopened=elapsed();
    assert.equal(page.pptx.slide.slideId,originalSlide.id);
    assert.equal(fresh.ast().presentation.slides[0].hidden,true);
    assert.equal(fresh.ast().presentation.slides.length,160);
  }finally{fresh.close()}
  const {readOoxmlArchive}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/document/dist/opc/opc/package.js')));
  const parts=bytes=>new Map([...readOoxmlArchive(bytes)].map(([k,b])=>[k,sha(b)]));
  const before=parts(original),after=parts(readFileSync(target));
  assert.deepEqual([...after.keys()].sort(),[...before.keys()].sort());
  report.changed=[...after.keys()].filter(k=>after.get(k)!==before.get(k));
  assert.deepEqual(report.changed,[originalSlide.partPath]);
  report.changedHash=after.get(originalSlide.partPath);
  report.unchanged=before.size-1;
  report.ok=true;
  if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'save-probe.json'),JSON.stringify(report,null,2)+'\n');
  passed('C-05','C-06',mode);
}
