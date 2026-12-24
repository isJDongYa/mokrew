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
import {join} from 'node:path';
import {copyFileSync,readFileSync,writeFileSync} from 'node:fs';
import {peer,selectSharedFiles} from './check-document-peer.mjs';
import {pptxGuideDesktopDriver} from './check-pptx-slide-guides-desktop.mjs';
import {typeInSlideShape} from './check-pptx-text-input.mjs';
import {chooseTextTool} from './pptx-selected-text-controls.mjs';

export const concurrentFitFixtures=['arch07-shrink-16-0e740cc2b025.pptx'];
const screen='.document-body .slide-surface[data-document-page="1"]:not([hidden])';
const stage='.office-slideshow[open] .office-slideshow-stage';
const shape=screen+' [data-slide-shape="3"]';
const file=concurrentFitFixtures[0];
const hash=data=>createHash('sha256').update(data).digest('hex');

function inspect(selector,show) {
  const surface=document.querySelector(selector);
  const owner=surface?.querySelector('[data-slide-text-object="slide:3"],[data-presentation-shape="3"]');
  const box=owner?.querySelector('.slide-text-box');
  if(!box)return;
  const lines=[...box.querySelectorAll('[data-slide-line]')].map(node=>{
    const bounds=node.getBoundingClientRect();
    const point={x:bounds.x+bounds.width/2,y:bounds.y+bounds.height/2};
    return {end:Number(node.dataset.slideLine)+node.textContent.length,point,
      hit:document.elementFromPoint(point.x,point.y)?.closest('[data-slide-text-object]')?.dataset.slideTextObject.slice(6)};
  });
  const revision=surface.dataset.documentRevision;
  return {documentId:document.querySelector('.tab[data-active=true]')?.dataset.documentId,
    show,revision,snapshot:surface.dataset.snapshot,text:box.textContent,
    source:box.dataset.slideTextOwner,scale:+box.style.getPropertyValue('--slide-text-scale'),lines};
}

// The stage publishes the frozen revision before its text is laid out.
// Observe the very first layout, then let the next frame test the stable state.
function launchShow(button,selector,read) {
  return new Promise(resolve=>{
    const mount=new MutationObserver(()=>{
      const surface=document.querySelector(selector);
      if(!surface?.querySelector('.slide-text-box'))return;
      mount.disconnect();
      const layout=new ResizeObserver(([entry])=>{
        if(!entry.contentRect.width||!entry.contentRect.height)return;
        layout.disconnect();
        const first=read(selector,true);
        requestAnimationFrame(()=>resolve(first));
      });
      layout.observe(surface);
    });
    mount.observe(document.body,{childList:true,subtree:true});
    button.click();
  });
}

export async function checkConcurrentFit(ctx){
  const {host,ui,until,savedChecklistSamples:out}=ctx;
  const guide=pptxGuideDesktopDriver(ctx);
  const path=join(ctx.project,file);
  const report={file,source:hash(readFileSync(path)),build:readFileSync(join(ctx.tree,'tree-lock.sha256'),'utf8').trim(),events:[]};
  const record=(phase,detail)=>{
    report.events.push({phase,...detail});
    writeFileSync(join(out,'concurrent.json'),JSON.stringify(report,null,2));
    console.log(phase);
  };
  await ctx.resize(1640,980);
  await selectSharedFiles(ctx,ctx);
  await guide.open(file);
  const id=await ctx.activeDocument();
  const runtime=host.runtime.tree.startById('mokrew.document.pptx');
  const session=runtime.get(id).native;
  const see=(view,show=false)=>view.evaluate('('+inspect.toString()+')('+JSON.stringify(show?stage:screen)+','+show+')');
  const click=async(view,selector)=>{
    await until(()=>view.evaluate('Boolean('+ui(selector)+'?.getClientRects().length)'),'visible '+selector);
    await view.evaluate(ui(selector)+'.click()');
  };
  const open=async view=>{
    await until(()=>view.evaluate('Boolean('+ui('#activity [data-rail-view="files"]')+' && document.body.innerText.includes("Desktop fixture session"))'),'second workbench');
    await selectSharedFiles(ctx,view);
    await click(view,'.file-row[aria-label="'+file+'"]');
    await until(async()=>(await see(view))?.documentId===id,'peer opened same document');
    if(await view.evaluate('Boolean('+ui('.document-mode[aria-label="编辑"]')+')'))
      await click(view,'.document-mode[aria-label="编辑"]');
  };
  const prompt='dialog.slide-text-fit-dialog[open]';
  const choose=async(view,length,next,hold=false)=>{
    const self={...view,ui,until,hit:(_label,selector)=>click(view,selector)};
    const before=await guide.status();
    const point=await until(async()=>(await see(view))?.lines[0]?.point,'native first line');
    for(const type of ['mousePressed','mouseReleased'])await view.call('Input.dispatchMouseEvent',{type,...point,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
    await click(view,'.document-ribbon:not([hidden]) [role=tab][aria-label="开始"]');
    await chooseTextTool(self,'编辑后核对框尺寸');
    await typeInSlideShape(self,screen,'3',length,next);
    if(hold)return;
    await until(()=>view.evaluate('!!'+ui(prompt)),'fit ready');
    assert.equal(await view.evaluate('!!'+ui(prompt+' select')),false);
    const label=await view.evaluate(ui(prompt)+'.innerText');
    record('proposal',{length,label});
    await click(view,prompt+' button[aria-label="只提交文字"]:enabled');
    await until(async()=>(await guide.status()).cursor===before.cursor+1,'one text edit');
    await guide.painted();
  };
  const text='1234567890'.repeat(4)+'1';
  const gate=Promise.withResolvers();
  const project=runtime.driver.projection;
  const completion=Promise.withResolvers();
  let captured;
  let active;
  const invoke=async(name,input)=>{
    let r=await host.runtime.dispatch('tool.invoke',{workspace:ctx.workspace.id,name,input:{...input,id:await ctx.activeDocument()}});
    if(r.detailResource)r=JSON.parse(host.runtime.resources.bytes(r.detailResource));
    assert.equal(r.ok,true,r.text);
    return r.value??JSON.parse(r.text);
  };
  const read=()=>invoke('document_read',{pptx:{scope:'shape',slideId:'256',shapeId:'3',detail:true}});
  try {
    await choose(ctx,16,'7');
    record('main',{status:await guide.status(),view:await see(ctx),agent:await read()});
    await peer(ctx,async show=>{
      await open(show);
      await peer(ctx,async other=>{
        await open(other);
        await choose(other,17,text.slice(17));
        await click(show,'.document-ribbon:not([hidden]) [role=tab][aria-label="放映"]');
        const start=ui('.document-ribbon:not([hidden]) button[aria-label="从头放映"]');
        await until(()=>show.evaluate('Boolean('+start+'?.getClientRects().length)'),'visible start show');
        const first=await show.evaluate('('+launchShow.toString()+')('+start+','+JSON.stringify(stage)+','+inspect.toString()+')');
        record('first-layout',{first});
        const prior=await guide.status();
        const state=async()=>({a:await see(ctx),b:await see(other),frozen:await see(show,true)});
        const frames=await until(async()=>{
          const values=await state();
          return Object.values(values).every(v=>v?.text===text&&String(prior.revision)===v.revision)&&values;
        },'two editors and frozen show on one revision');
        active={root:session.ast(),prior,frames};
        const panel=(await host.runtime.dispatch('document.preview',{id,view:'workbench'})).content;
        const frame=panel.presentation.slides[0].textFrames['3'];
        record('concurrent',{prior,frames,frame,agent:await read()});
        assert.deepEqual(frame.lines.map(l=>l.end),[21,41]);
        assert.equal(first.revision,String(prior.revision));
        assert.equal(first.snapshot,frames.frozen.snapshot);
        assert.equal(first.text,text);
        for(const view of [first,frames.a,frames.b,frames.frozen]){
          assert.equal(view.source,'engine');
          assert.equal(view.scale,frame.displayScale??frame.scale);
          assert.deepEqual(view.lines.map(l=>l.end),[21,41]);
        }
        for(const view of [frames.a,frames.b]){
          assert.deepEqual(view.lines.map(l=>l.hit),['3','3']);
        }
        await ctx.shot('first-view');
        await other.shoot('second-view');
        await show.shoot('playing');
        // Delay the real result after the provider computed it, then close this client.
        runtime.driver.projection=async function(...args) {
          const result=await project.apply(this,args);
          const request=args[1];
          if(request.view==='presentation-text-fit'){
            captured={revision:result.revision,combined:result.combined,target:request.target};
            await gate.promise;
            completion.resolve();
          }
          return result;
        };
        await choose(other,text.length,'2',true);
        await until(()=>captured,'late native measurement');
        assert.equal(captured.revision,session.state().revision);
        assert.equal(captured.target,undefined);
        assert.equal(captured.combined,undefined);
        record('pending',{view:other.pid,result:captured});
      });
      record('closed',{view:await see(ctx),playback:await see(show,true)});
      gate.resolve();
      await completion.promise;
      await guide.nextFrame();
      const retained={a:await see(ctx),frozen:await see(show,true)};
      record('late',{...retained,status:await guide.status(),agent:await read()});
      assert.equal(session.ast(),active.root);
      assert.equal((await guide.status()).revision,active.prior.revision);
      assert.deepEqual(retained.a,active.frames.a);
      assert.deepEqual(retained.frozen,active.frames.frozen);
      const point=retained.a.lines[1].point;
      for(const type of ['mousePressed','mouseReleased'])await ctx.call('Input.dispatchMouseEvent',{type,...point,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
      await until(()=>ctx.evaluate('!!'+ui(shape+'.office-active-object')),'hit kept frame');
    });
  }finally{gate.resolve();runtime.driver.projection=project}
  for (const [label,value] of [['撤销',text.slice(0,17)],['重做',text]]) {
    await guide.history(label);
    await until(async()=>(await see(ctx))?.text===value,label);
    assert.equal((await read()).content.pptx.shape.text,value);
    record(label,{frame:await see(ctx),agent:await read()});
  }
  await ctx.saveDocument();
  copyFileSync(path,join(out,'saved.pptx'));
  await ctx.reopenSavedOffice(file,screen);
  await guide.edit();
  const cold=await read();
  assert.equal(cold.content.pptx.shape.text,text);
  await invoke('document_edit',{revision:cold.document.revision,requestId:'resume',command:{
    kind:'presentation.setShapeTextCharacters',slideId:'256',shapeId:'3',
    replacements:[{paragraphIndex:0,runIndex:0,expected:text,text:text+'9'}]}});
  await until(async()=>(await see(ctx))?.text===text+'9','new edit after closing');
  record('reopened',{sha:hash(readFileSync(path)),cold,edited:await read(),view:await see(ctx)});
}
