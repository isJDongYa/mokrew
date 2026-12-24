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
import {join} from 'node:path';
import {readFileSync,writeFileSync} from 'node:fs';
import assert from 'node:assert/strict';
import {pptxGuideDesktopDriver} from './check-pptx-slide-guides-desktop.mjs';

const file='arch07-input-b0d15b5a6861.pptx';
export const lateFrameFixtures=[file];
const sha=b=>createHash('sha256').update(b).digest('hex');
const page='.document-body .slide-surface[data-document-page="1"]:not([hidden])';

function display(paper){
  const node=document.querySelector(paper+' [data-slide-shape="3"] > .slide-text-box');
  if(!node || node.dataset.slideTextOwner!=='engine')return;
  return {text:node.textContent,scale:+node.style.getPropertyValue('--slide-text-scale'),
    lines:[...node.querySelectorAll('[data-slide-line]')].map(span=>{
      const {x,y,width,height}=span.getBoundingClientRect();
      const point={x:x+width*.55,y:y+height*.4};
      const hit=document.elementFromPoint(point.x,point.y)?.closest('[data-slide-shape]')?.dataset.slideShape;
      return {x,y,width,height,hit,point,end:Number(span.dataset.slideLine)+span.textContent.length};
    })};
}

export async function checkLateFrame(ctx){
  const {host,until,evaluate,shot,activeDocument,tree,project,workspace,call,saveDocument,
    reopenSavedOffice,savedChecklistSamples:out}=ctx;
  const g=pptxGuideDesktopDriver(ctx);
  const path=join(project,file);
  const report={file,build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),source:sha(readFileSync(path))};
  const stale=new Map(), sent=new Set(), gate=Promise.withResolvers();
  const write=()=>writeFileSync(join(out,'late.json'),JSON.stringify(report,null,2));
  await ctx.resize(1660,1020);
  await g.open(file);
  const id=await activeDocument(), before=await g.status();
  const engine=host.runtime.tree.startById('mokrew.document.pptx');
  const projectView=engine.driver.projection;
  const selector={scope:'layout',slideId:'256',shapeId:'3',detail:true};
  const box=result=>result.pptx.boxes.items.find(b=>b.shapeId==='3');
  const frame=result=>result.presentation.slides[0].textFrames['3'];
  const ask=view=>host.runtime.dispatch('document.preview',{id,view,...(view==='pptx-agent-ast'?{selector}:{})});
  const agent=async(name,input)=>{
    let answer=await host.runtime.dispatch('tool.invoke',{workspace:workspace.id,name,input:{id:await activeDocument(),...input}});
    if(answer.detailResource)answer=JSON.parse(host.runtime.resources.bytes(answer.detailResource));
    assert.ok(answer.ok,answer.text?.slice(0,180));
    return answer.value??JSON.parse(answer.text);
  };
  const layout=async()=>JSON.parse(JSON.stringify(box((await agent('document_read',{pptx:selector})).content)));
  const screen=()=>evaluate('('+display+')('+JSON.stringify(page)+')');
  const changed='1234567890'.repeat(4)+'1';
  engine.driver.projection=async function(...args){
    const value=await projectView.apply(this,args);
    const request=args[1];
    if((request.view==='workbench'||request.view==='pptx-agent-ast' && request.selector?.scope==='layout')&&!sent.has(request.view)){
      sent.add(request.view);
      stale.set(request.view,value);
      await gate.promise;
    }
    return value;
  };
  try {
    const pending=Promise.all([ask('workbench'),ask('pptx-agent-ast')]);
    await until(()=>stale.size===2,'two computed projections blocked before publication');
    const old=stale.get('pptx-agent-ast');
    report.old={snapshot:old.snapshot,box:box(old),frame:frame(stale.get('workbench'))};
    await agent('document_edit',{revision:before.revision,requestId:'late-glyphs',command:{
      kind:'presentation.setShapeText',slideId:'256',shapeId:'3',paragraphs:[{runs:[{text:changed,fontSize:24,fontFamily:'Courier New'}]}]}});
    await g.painted();
    report.current=await until(async()=>{const x=await screen();return x?.text===changed&&x.lines.length===2&&x},'new two-line shape');
    const loaded=await layout();
    assert.notEqual(loaded.scale,report.old.box.scale);
    assert.notDeepEqual(loaded.lines,report.old.box.lines);
    await shot('before-old-release');
    gate.resolve();
    const [render,inspection]=await pending;
    const current=await g.status();
    report.now={snapshot:inspection.content.snapshot,revision:current.revision,box:box(inspection.content),frame:frame(render.content)};
    assert.notEqual(report.now.snapshot,old.snapshot);
    assert.equal(current.revision,before.revision+1);
    for(const result of [render,inspection])assert.equal(result.document.revision,current.revision);
    assert.deepEqual(JSON.parse(JSON.stringify(report.now.box)),loaded);
    assert.deepEqual(await layout(),loaded);
    assert.equal(report.now.frame.scale,loaded.scale);
    assert.equal(report.current.scale,loaded.scale);
    assert.deepEqual(report.current.lines.map(l=>l.end),loaded.lines.map(l=>l.end));
    report.returned=await screen();
    assert.deepEqual(report.returned,report.current);
    const point=report.returned.lines[1].point;
    assert.equal(report.returned.lines[1].hit,'3');
    for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{type,...point,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
    await until(()=>evaluate('!!'+ctx.ui(page+' [data-slide-shape="3"].office-active-object')),'hit new second line');
    await shot('second-line-after-old-release');
    await g.history('撤销');
    await until(async()=>(await g.status()).cursor===0,'revert');
    assert.deepEqual((await layout()).lines,JSON.parse(JSON.stringify(report.old.box.lines)));
    await g.history('重做');
    await until(async()=>(await g.status()).cursor===1,'redo');
    assert.deepEqual((await layout()).lines,loaded.lines);
    await saveDocument();
    const stored=readFileSync(path);
    writeFileSync(join(out,'fresh.pptx'),stored);
    report.saved=sha(stored);
    await reopenSavedOffice(file,page);
    assert.notEqual(await activeDocument(),id);
    report.reopened=await layout();
    assert.deepEqual(report.reopened.lines,loaded.lines);
    assert.equal(report.reopened.scale,loaded.scale);
  }finally{
    gate.resolve();
    engine.driver.projection=projectView;
    write();
  }
}
