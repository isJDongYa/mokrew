import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {join} from 'node:path';
import {copyFileSync,readFileSync,writeFileSync} from 'node:fs';
import {peer,selectSharedFiles} from './check-document-peer.mjs';
import {pptxGuideDesktopDriver} from './check-pptx-slide-guides-desktop.mjs';
import {typeInSlideShape} from './check-pptx-text-input.mjs';
import {chooseTextTool} from './pptx-selected-text-controls.mjs';
import {interopFixtures} from './check-pptx-interop-desktop.mjs';

export {interopFixtures,prepareInterop} from './check-pptx-interop-desktop.mjs';
const screen='.document-body .slide-surface[data-document-page="1"]:not([hidden])';
const stage='.office-slideshow[open] .office-slideshow-stage';
const shape=screen+' [data-slide-shape="3"]';
const file=interopFixtures[0];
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
  const choose=async(view,index,length,hold=false)=>{
    const self={...view,ui,until,hit:(_label,selector)=>click(view,selector)};
    const before=await guide.status();
    const point=await until(async()=>(await see(view))?.lines[0]?.point,'native first line');
    for(const type of ['mousePressed','mouseReleased'])await view.call('Input.dispatchMouseEvent',{type,...point,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
    await click(view,'.document-ribbon:not([hidden]) [role=tab][aria-label="开始"]');
    await chooseTextTool(self,'编辑后核对框尺寸');
    await typeInSlideShape(self,screen,'3',length,String((length+1)%10));
    const select=ui(prompt+' select');
    await until(()=>view.evaluate(select+'?.options.length===3'),'review target');
    await view.evaluate('(()=>{const field='+select+';field.value="'+index+'";field.dispatchEvent(new Event("change",{bubbles:true}))})()');
    if(hold)return;
    await until(()=>view.evaluate('!'+ui(prompt)+'.innerText.includes("正在试排")'),'fit ready');
    const label=await view.evaluate(ui(prompt)+'.innerText');
    record('proposal',{index,length,label});
    await click(view,prompt+' button[aria-label="调整并提交"]:enabled');
    await until(async()=>(await guide.status()).cursor===before.cursor+1,'one text edit');
    await guide.painted();
  };
  const text='123456789012345678';
  const gate=Promise.withResolvers();
  const project=runtime.driver.projection;
  const completion=Promise.withResolvers();
  const capture=Promise.withResolvers();
  let active;
  const invoke=async(name,input)=>{
    let r=await host.runtime.dispatch('tool.invoke',{workspace:ctx.workspace.id,name,input:{...input,id:await ctx.activeDocument()}});
    if(r.detailResource)r=JSON.parse(host.runtime.resources.bytes(r.detailResource));
    assert.equal(r.ok,true,r.text);
    return r.value??JSON.parse(r.text);
  };
  const read=()=>invoke('document_read',{pptx:{scope:'shape',slideId:'256',shapeId:'3',detail:true}});
  try {
    await choose(ctx,0,16);
    record('main',{status:await guide.status(),view:await see(ctx),agent:await read()});
    await peer(ctx,async show=>{
      await open(show);
      await peer(ctx,async other=>{
        await open(other);
        await choose(other,1,17);
        await click(show,'.document-ribbon:not([hidden]) [role=tab][aria-label="放映"]');
        await click(show,'.document-ribbon:not([hidden]) button[aria-label="从头放映"]');
        const prior=await guide.status();
        const state=async()=>({a:await see(ctx),b:await see(other),frozen:await see(show,true)});
        const frames=await until(async()=>{
          const values=await state();
          return Object.values(values).every(v=>v?.text===text&&String(prior.revision)===v.revision)&&values;
        },'two fit contexts and frozen show on one revision');
        active={root:session.ast(),prior,frames};
        record('concurrent',{prior,frames,agent:await read()});
        assert.equal(frames.a.scale,.9);
        assert.equal(frames.b.scale,22/24);
        for(const view of [frames.a,frames.b]){
          assert.equal(view.source,'engine');
          assert.deepEqual(view.lines.map(l=>l.hit),['3','3']);
        }
        await ctx.shot('first-view');
        await other.shoot('second-view');
        await show.shoot('playing');
        // Delay the real result after the provider computed it, then close this client.
        runtime.driver.projection=async function(...args) {
          const result=await project.apply(this,args);
          const request=args[1];
          if(request.view==='presentation-text-fit'&&request.target){
            capture.resolve({revision:result.revision,proposal:result.proposed,target:request.target});
            await gate.promise;
            completion.resolve();
          }
          return result;
        };
        await choose(other,1,18,true);
        record('pending',{view:other.pid,result:await capture.promise});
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
  for (const [label,value] of [['撤销',text.slice(0,-1)],['重做',text]]) {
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
