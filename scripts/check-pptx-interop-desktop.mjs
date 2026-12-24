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
import {copyFileSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {checkSessionDesktop} from './check-document-session-desktop.mjs';
import {chooseTextTool} from './pptx-selected-text-controls.mjs';
import {commitSlideText,selectSlideText} from './check-pptx-text-input.mjs';

const number=k=>'1234567890'.repeat(Math.ceil(k/10)).slice(0,k);
const scenario=process.env.MOKREW_PPTX_FIT_CASE ?? 'PF-06';
const measuredStep=['PF-05','PF-14'].includes(scenario);
const cases={
  'CM-02':['3',16,18,.925,20],
  'CM-03':['3',16,17,.925,0],
  'CM-08':['3',16,17,.925,0],
  'PF-02':['3',16,320,.25,20],
  'PF-03':['3',8,41,.7,20],
  'PF-04':['3',16,18,.925,20],
  'PF-11':['3',16,18,.925,20],
  'PF-05':['3',8,16,1,0],
  'PF-06':['3',16,17,.925,0],
  'PF-07':['5',8,41,.85,20],
  'PF-08':['7',8,41,.7,20],
  'PF-09':['9',8,41,.925,10],
  'PF-10':['11',8,41,1,10],
  'PF-12':['5',8,41,1,0],
  'PF-13':['3',16,320,.25,20],
  'PF-14':['3',8,41,.7,0],
  'PF-15-fast':['3',16,17,.925,0],
  'PF-15-stable':['3',16,17,.925,0],
};
const target={product:measuredStep?'desktop-slides':'powerpoint',platform:'macos',
  version:measuredStep?'12.1.29182':'16.118.26121439',fonts:'Courier New',language:'zh-CN',purpose:'display'};
export const interopFixtures=['arch07-input-b0d15b5a6861.pptx'];
export function prepareInterop(project){
  if(!measuredStep) copyFileSync(process.env.MOKREW_PPTX_INTEROP_SOURCE,join(project,interopFixtures[0]));
}

export async function checkInteropFit(ctx){
  const {call,until,evaluate,ui,host,hit,shot,savedChecklistSamples}=ctx;
  const [shapeId,base,size,scale,reduction]=cases[scenario];
  const initial=number(base),changed=number(size);
  const surface='.slide-surface[data-document-page="1"]:not([hidden])';
  const title=ui(surface+' [data-slide-text-object="slide:'+shapeId+'"]');
  const owner=surface+' [data-slide-shape="'+shapeId+'"]';
  const show=text=>until(()=>evaluate('('+title+'?.textContent??"").replace(/\\s/gu,"")==='+JSON.stringify(text.replace(/\s/gu,''))),'slide text '+text.length);
  const textCommand=(expected,text)=>({kind:'presentation.setShapeTextCharacters',slideId:'256',shapeId,
    replacements:[{paragraphIndex:0,runIndex:0,expected,text}]});
  let explicitFit;
  const inspect=async(id,snapshot,recipient)=>{
    const {content}=await host.runtime.dispatch('document.preview',{id,view:'pptx-agent-ast',target:recipient,
      selector:{scope:'layout',slideId:'256',shapeId,detail:true,snapshot,characterLimit:48}});
    assert.equal(content.snapshot,snapshot);
    return content.pptx.boxes.items[0];
  };
  function check(box,ratio,gap) {
    assert.equal(box.fonts[0].family,'Courier New');
    assert.equal(box.fonts[0].originalSize,24);
    assert.equal(box.scale,ratio);
    assert.equal(box.lineSpaceReduction,gap);
    assert.equal(box.authoredFit.fontScale,explicitFit?.fontScale);
    assert.equal(box.authoredFit.lineSpaceReduction,explicitFit?.lineSpaceReduction);
    assert.deepEqual(box.displaySizes,[Math.round(24*ratio)]);
    if(scenario!=='PF-12')assert.equal(box.fitMethod,measuredStep?'measured-steps':'joint-reflow');
  }
  async function query(read,initialStage=true) {
    const {content}=await read({pptx:{scope:'slide',page:1}});
    const slideId=content.pptx.slide.slideId;
    assert.equal(slideId,'256');
    const {snapshot}=content;
    const reply=await read({pptx:{scope:'shape',slideId,shapeId,snapshot,detail:true}});
    assert.equal(reply.content.snapshot,snapshot);
    const text=await read({pptx:{scope:'text',slideId,shapeId,snapshot,limit:20}});
    assert.equal(text.content.snapshot,snapshot);
    const value=text.content.pptx.paragraphs.items.map(p=>p.text).join('\n');
    const saved=reply.document.readSource==='saved';
    const box=saved?undefined:await inspect(reply.document.id,snapshot,target);
    const native=saved?undefined:await inspect(reply.document.id,snapshot);
    if(native)assert.deepEqual(native.authoredFit,box.authoredFit);
    if(box && initialStage && value===changed)check(box,scale,reduction);
    const hits=[];
    if(box && scenario==='PF-06') {
      for(const [layout,profile] of [[box,target],[native,undefined]]){
        for(const glyph of layout.characters.items.filter(g=>[15,16,17,20,21].includes(g.start))) {
          const midpoint=key=>Math.round(glyph.visible.reduce((sum,p)=>sum+p[key],0)/glyph.visible.length);
          const region={x:midpoint('x')-250,y:midpoint('y')-250,width:500,height:500};
          const hit=(await host.runtime.dispatch('document.preview',{id:reply.document.id,view:'pptx-agent-ast',target:profile,
            selector:{scope:'region',slideId,detail:true,snapshot,region}})).content.pptx.hits.items.find(item=>item.shapeId===shapeId);
          assert.ok(hit?.textRanges?.some(r=>r.start===glyph.start && r.end===glyph.end));
          hits.push({profile,region,ranges:hit.textRanges});
        }
      }
    }
    return {reply,slideId,shapeId,value,box,native,hits};
  }
  async function manual({reply,value},next=changed) {
    const editor=ui(owner+' [data-slide-inline-editor]');
    await until(()=>evaluate('Boolean('+ui(owner)+')'),'mount slide text');
    if(scenario==='PF-12'){
      await evaluate(ui(owner)+'.focus({preventScroll:true})');
      for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'F2',code:'F2',windowsVirtualKeyCode:113});
      await until(()=>evaluate('document.activeElement==='+editor),'input before cancel');
      await evaluate(selectSlideText(editor,value.length));
      await call('Input.insertText',{text:next.slice(value.length)});
      await until(()=>evaluate(editor+'?.textContent==='+JSON.stringify(next)),'complete draft');
      for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
      await until(()=>evaluate('!'+editor),'cancel input');
      await show(value);
      const after=await host.runtime.dispatch('document.status',{id:reply.document.id});
      const current=await host.runtime.dispatch('document.preview',{id:reply.document.id,view:'pptx-agent-ast',
        selector:{scope:'shape',slideId:'256',shapeId,detail:true,snapshot:reply.content.snapshot}});
      assert.equal(after.historyNode,reply.document.historyNode);
      assert.deepEqual(current.content.pptx.shape.bounds,reply.content.pptx.shape.bounds);
      writeFileSync(join(savedChecklistSamples,'cancelled.json'),JSON.stringify({after,shape:current.content.pptx.shape},null,2));
    }
    await ctx.mouseClick(owner);
    await hit('home tools','.document-ribbon [role=tab][aria-label="开始"]');
    await chooseTextTool(ctx,'编辑后核对框尺寸');
    await evaluate(ui(owner)+'.focus({preventScroll:true})');
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'F2',code:'F2',windowsVirtualKeyCode:113});
    await until(()=>evaluate('document.activeElement==='+editor),'inline text editor');
    await evaluate(selectSlideText(editor,value.length));
    if(scenario.startsWith('PF-15')){
      const marked=async text=>call('Input.imeSetComposition',{text,selectionStart:text.length,selectionEnd:text.length});
      await marked('7');
      await until(()=>evaluate(editor+'?.hasAttribute("data-slide-text-composing")'),'real composition started');
      const before=await host.runtime.dispatch('document.status',{id:reply.document.id});
      assert.equal(before.revision,reply.document.revision);
      await marked('');
      await until(()=>evaluate(editor+'?.textContent==='+JSON.stringify(value)),'cancel composition');
      await evaluate(selectSlideText(editor,value.length));
      await marked('88');
      const live=await host.runtime.dispatch('document.preview',{id:reply.document.id,view:'pptx-agent-ast',
        selector:{scope:'shape',slideId:'256',shapeId,detail:true,snapshot:reply.content.snapshot}});
      assert.equal(live.content.pptx.shape.text,value);
      assert.equal((await host.runtime.dispatch('document.status',{id:reply.document.id})).cursor,before.cursor);
      await shot('composition-'+next.length);
      writeFileSync(join(savedChecklistSamples,'composition-'+next.length+'.json'),JSON.stringify({before,live},null,2));
    }
    await call('Input.insertText',{text:next.slice(value.length)});
    await commitSlideText(ctx);
    const prompt='dialog.slide-text-fit-dialog[open]';
    await until(()=>evaluate('!!'+ui(prompt)),'measure document before commit');
    const result=await evaluate(ui(prompt)+'.innerText');
    console.log('Measured',result);
    const resize=scenario==='PF-12';
    assert.equal(await evaluate('!!'+ui(prompt+' select')),false);
    assert.equal(await evaluate('!!'+ui(prompt+' button[aria-label="调整并提交"]')+'?.offsetWidth'),resize,result);
    const status=await host.runtime.dispatch('document.status',{id:reply.document.id});
    assert.equal(status.revision,reply.document.revision);
    assert.equal(status.dirty,reply.document.dirty);
    await shot('fit-proposal');
    await hit('apply text with the confirmed size',prompt+' button[aria-label="'+(resize?'调整并提交':'只提交文字')+'"]');
    try {
      await until(async()=>(await host.runtime.dispatch('document.status',{id:reply.document.id})).dirty,'text commit');
    } catch(error) {
      await shot('fit-failure');
      console.error('Status',await evaluate('document.body.innerText.slice(-1500)'));
      throw error;
    }
  }
  let agentCommand;
  await checkSessionDesktop(ctx,{
    name:interopFixtures[0],surface,initial,changed,show,query,manual,
    async beforeAgent({reply,value}){
      agentCommand=textCommand(value,changed);
      if(scenario!=='PF-12')return;
      const {id,revision}=reply.document;
      const preview=fields=>host.runtime.dispatch('document.preview',{id,revision,view:'presentation-text-fit',command:agentCommand,...fields});
      const measured=(await preview({target})).content;
      assert.equal(measured.combined,undefined);
      assert.equal(measured.proposed.resize,undefined);
      const {document,content:local}=await preview({});
      assert.equal(document.revision,revision);
      assert.equal(local.revision,measured.revision);
      assert.equal(local.combined.commands[1].bounds.height,1028700);
      assert.deepEqual(local.combined.commands[0],agentCommand);
      agentCommand=local.combined;
    },
    agent:()=>agentCommand,
    async afterAgent(){
      if(scenario!=='PF-14')return;
      const id=await ctx.activeDocument();
      const state=()=>host.runtime.dispatch('document.status',{id});
      const before=await state();
      const {pptx,snapshot}= (await host.runtime.dispatch('document.preview',{id,view:'pptx-agent-ast',
        selector:{scope:'layout',slideId:'256',shapeId,detail:true}})).content;
      const box=pptx.boxes.items[0];
      const ends=box.lines.map(line=>line.end);
      const stages=[];
      const grab=async(label,selector)=>{
        const lines=await until(()=>evaluate('(()=>{const base='+ui(selector)+';if(!base)return;'+
          'const box=[...base.querySelectorAll(".slide-text-box")].find(b=>b.textContent==='+JSON.stringify(changed)+');'+
          'if(!box?.dataset.slideTextOwner)return;return {owner:box.dataset.slideTextOwner,scale:+box.style.getPropertyValue("--slide-text-scale"),'+
          'ends:[...box.querySelectorAll("[data-slide-line]")].map(span=>Number(span.dataset.slideLine)+span.textContent.length)};})()'),label);
        stages.push({label,...lines});
        console.log(label,lines);
        assert.equal(lines.owner,'engine');
        assert.deepEqual(lines.ends,ends);
        assert.equal(lines.scale,box.scale);
      };
      await grab('editing','.document-body '+surface);
      await grab('thumbnail','.office-nav [data-slide-number="1"] .slide-surface');
      const panel=await host.runtime.dispatch('document.preview',{id,view:'workbench'});
      const frame=panel.content.presentation.slides[0].textFrames[shapeId];
      assert.deepEqual(frame.lines.map(l=>l.end),ends);
      const outputs=[];
      for(const width of [240,1920]) {
        const image=(await host.runtime.dispatch('document.preview',{id,view:'pptx-agent-page',
          selector:{snapshot,page:1,width}})).content;
        assert.equal(image.metadata.layoutHash,pptx.layoutHash);
        outputs.push({width,hash:image.metadata.sha256,layout:image.metadata.layoutHash});
        writeFileSync(join(savedChecklistSamples,'static-'+width+'.png'),Buffer.from(image.bytes));
      }
      await hit('present live revision','.document-ribbon:not([hidden]) [role=tab][aria-label="放映"]');
      await hit('start show','.document-ribbon:not([hidden]) button[aria-label="从头放映"]');
      const stage='.office-slideshow[open] .office-slideshow-stage';
      await grab('show',stage);
      await shot('show');
      await hit('end show','.office-slideshow[open] button[aria-label="关闭"]');
      await until(()=>evaluate('!'+ui(stage)),'exit show');
      await grab('returned','.document-body '+surface);
      const after=await state();
      assert.equal(before.revision,after.revision);
      assert.equal(before.cursor,after.cursor);
      writeFileSync(join(savedChecklistSamples,'published.json'),JSON.stringify({snapshot,pptx,before,after,stages,frame,outputs},null,2));
    },
    compare:(x,y)=>{
      assert.deepEqual(x.reply.content.pptx.shape.bounds,y.reply.content.pptx.shape.bounds);
      assert.deepEqual(x.native.lines,y.native.lines);
      assert.deepEqual(x.box.lines,y.box.lines);
      assert.deepEqual(x.box.authoredFit,y.box.authoredFit);
    },
  });
  const id=await ctx.activeDocument();
  const status=()=>host.runtime.dispatch('document.status',{id});
  if((await status()).mode!=='edit')await hit('edit reopened document','button.document-mode[aria-label="编辑"]');
  await until(async()=>(await status()).mode==='edit','edit mode after reopening');
  const invoke=async(name,input)=>{
    let result=await host.runtime.dispatch('tool.invoke',{workspace:ctx.workspace.id,name,input});
    if(result.detailResource)result=JSON.parse(host.runtime.resources.bytes(result.detailResource).toString('utf8'));
    assert.equal(result.ok,true,result.text);
    return result.value??JSON.parse(result.text);
  };
  const read=selector=>invoke('document_read',{id,...selector});
  let current=await query(read);
  const steps=[current];
  const record=()=>writeFileSync(join(savedChecklistSamples,'continuation.json'),JSON.stringify({scenario,target,steps},null,2)+'\n');
  const commit=async(command,value,ratio,gap)=>{
    const before=await status();
    await invoke('document_edit',{id,revision:before.revision,requestId:'fit-'+steps.length,command});
    await until(async()=>(await status()).cursor===before.cursor+1,'one committed edit');
    await show(value);
    current=await query(read,false);
    steps.push({...current,command});
    record();
    assert.equal(current.value,value);
    if(ratio!==undefined)check(current.box,ratio,gap);
  };
  const change=(n,ratio,gap)=>commit(textCommand(current.value,number(n)),number(n),ratio,gap);
  const where={slideId:'256',shapeId};
  const original=current.reply.content.pptx.shape.bounds;
  const move=(changes,ratio,gap)=>commit({kind:'presentation.setShapeTransform',...where,
    bounds:{...original,...changes}},current.value,ratio,gap);
  record();
  if(scenario==='CM-02'||scenario==='CM-03'){
    const targets=[target,{...target,product:'desktop-slides',version:'12.1.29182'}];
    const statusBefore=await status(),frames=[];
    const object=current.reply.content.pptx.shape.nodeId;
    const snapshot=current.reply.content.snapshot;
    const display=async fields=>(await host.runtime.dispatch('document.preview',{id,...fields})).content;
    for(const target of targets){
      const layout=await inspect(id,snapshot,target);
      const board=await display({view:'workbench',target});
      const frame=board.presentation.slides[0].textFrames[shapeId];
      assert.deepEqual(frame.lines.map(l=>l.end),layout.lines.map(l=>l.end));
      const print=await display({view:'presentation-print-page',snapshot,slideId:'256',target:{...target,purpose:'print'}});
      const picture=await display({view:'pptx-agent-page',target,selector:{snapshot,page:1,width:900}});
      assert.ok(print.base64 && picture.bytes.length>1000);
      writeFileSync(join(savedChecklistSamples,target.product+'-print.png'),Buffer.from(print.base64,'base64'));
      writeFileSync(join(savedChecklistSamples,target.product+'-static.png'),Buffer.from(picture.bytes));
      frames.push({target,layout,frame,print:print.sha256,picture:picture.metadata.sha256});
    }
    const review=await read({review:{stage:'save',targets,object}});
    const mismatch=await read({review:{stage:'save',targets:[{...target,fonts:'Arial'}],object}});
    assert.ok(mismatch.content.results[0].issues.some(i=>i.code==='target-font-mismatch'));
    assert.equal((await status()).historyNode,statusBefore.historyNode);
    assert.equal((await status()).revision,statusBefore.revision);
    writeFileSync(join(savedChecklistSamples,'profiles.json'),JSON.stringify({frames,review,mismatch},null,2));
    if(scenario==='CM-03'){
      await commit({kind:'presentation.setTextBoxProperties',...where,properties:{overflow:'none'}},current.value);
      assert.equal(current.box.fit,'none');
      assert.equal(current.box.scale,1);
    }else await change(17,.925,0);
  }else if(scenario==='CM-08'){
    await change(18,.925,20);
    const previous=await status();
    const original=join(ctx.project,interopFixtures[0]);
    const bytes=readFileSync(original);
    await ctx.mouseClick(surface+' [data-slide-shape="5"]');
    await hit('file menu','.document-ribbon:not([hidden]) .office-file-menu');
    await hit('review one shape','[role=menuitem][aria-label="兼容性检查"]');
    const dialog='.office-review[open]';
    const report=()=>evaluate(ui(dialog)+'?.innerText');
    await until(async()=>(await report())?.includes('pptx:shape:256:5'),'selected frame');
    const summary=await report();
    assert.ok(!await evaluate('Boolean('+ui(dialog+' select, '+dialog+' input[type=checkbox]')+')'));
    assert.ok(!summary.includes('副本'));
    await shot('save-review');
    await hit('close review',dialog+' header button');
    await until(()=>evaluate('!'+ui(dialog)),'review dismissed');
    assert.deepEqual(readFileSync(original),bytes);
    const after=await status();
    assert.equal(after.historyNode,previous.historyNode);
    assert.equal(after.revision,previous.revision);
    assert.equal(after.dirty,true);
    writeFileSync(join(savedChecklistSamples,'save-review.json'),JSON.stringify({summary,previous,after},null,2));
  }else if(scenario==='PF-14'){
    await change(17,.9,0);
  }else if(scenario==='PF-02'){
    await change(8,1,0);
    await change(17,.925,0);
    const prior=current.box;
    explicitFit={fontScale:25,lineSpaceReduction:20};
    await commit({kind:'presentation.setTextBoxProperties',...where,properties:explicitFit},number(17));
    assert.equal(current.box.initialScale,.25);
    assert.equal(current.box.scale,.925);
    assert.equal(current.box.fonts[0].originalSize,24);
    assert.deepEqual(current.box.lines,prior.lines);
    await change(8,1,0);
    await change(17,.925,0);
  }else if(scenario==='PF-03'){
    const items=[];
    for(const [other,fit,lines] of [['5','shape-autofit',3],['7','none',3],['9','text-autofit',3],['11','text-autofit',1]]){
      const addr={...where,shapeId:other};
      const command={...textCommand(number(8),changed),...addr};
      const readShape=async()=>read({pptx:{scope:'shape',...addr,detail:true}});
      const before=await readShape();
      await commit(command,changed);
      const reply=await readShape();
      const box=await host.runtime.dispatch('document.preview',{id,view:'pptx-agent-ast',target,
        selector:{scope:'layout',...addr,detail:true,snapshot:reply.content.snapshot}});
      const layout=box.content.pptx.boxes.items[0];
      assert.equal(layout.fit,fit);
      assert.equal(layout.lineCount,lines);
      assert.equal(layout.scale,1);
      const after=reply.content.pptx.shape.bounds;
      if(other==='5')assert.equal(layout.requiredHeight,1107996);
      assert.deepEqual(before.content.pptx.shape.bounds,after);
      items.push({addr,before,after,layout});
    }
    await commit({kind:'presentation.setTextBoxProperties',...where,properties:{wrap:'none'}},changed);
    assert.equal(current.box.lineCount,1);
    writeFileSync(join(savedChecklistSamples,'modes.json'),JSON.stringify(items,null,2));
  }else if(scenario==='PF-04'){
    const accepted=current.box.fitAttempts.at(-1);
    assert.equal(accepted.scale,.925);
    assert.equal(accepted.reduction,20);
    assert.equal(accepted.lineCount,2);
    await move({height:Math.round(accepted.usedHeight*12700)},.925,20);
    assert.equal(current.box.fitAttempts.at(-1).excessHeight,0);
    await change(35);
    const previous=current.box.fitAttempts.find(p=>p.scale===.925 && p.reduction===20);
    assert.equal(previous.lineCount,3);
    assert.equal(previous.fits,false);
    await change(18,.925,20);
  }else if(scenario==='PF-11'){
    // Independent enumeration of measured one-column digit advances in
    // points. Widths were read back at the recipient, not from the solver.
    const options=[[1,0,14.375,24],[1,10,14.375,24],[.925,0,13.25,22],[.925,10,13.25,22],[.925,20,13.25,22],
      [.85,20,12,20],[.775,20,11.375,19],[.7,20,10.25,17]];
    const results=[];
    for(const w of [238.6,238.4,225.4,225.1,215.9,215.6,238.6]){
      await move({width:Math.round(w*12700)});
      const oracle=options.map(([ratio,leading,advance,pt])=>{
        const each=Math.floor((w+.05)/advance);
        const lines=Math.ceil(size/each);
        const height=1.2*pt*(lines-leading*(lines-.25)/100);
        return {ratio,leading,each,lines,height,ok:height<=47.57};
      });
      const selected=oracle.find(x=>x.ok);
      assert.equal(current.box.scale,selected.ratio);
      assert.equal(current.box.lineSpaceReduction,selected.leading);
      assert.equal(current.box.lineCount,selected.lines);
      assert.equal(current.box.fitAttempts.length,oracle.indexOf(selected)+1);
      for(const [i,candidate] of current.box.fitAttempts.entries()) {
        assert.equal(candidate.scale,oracle[i].ratio);
        assert.equal(candidate.reduction,oracle[i].leading);
        assert.equal(candidate.lineCount,oracle[i].lines);
        assert.ok(Math.abs(candidate.usedHeight-oracle[i].height)<.01);
        assert.equal(candidate.fits,oracle[i].ok);
      }
      results.push({w,oracle,selected});
    }
    writeFileSync(join(savedChecklistSamples,'enumeration.json'),JSON.stringify(results,null,2));
  }else if(scenario==='PF-05'){
    for(const [n,ratio] of [[17,.9],[40,.8],[41,.7],[8,1]])await change(n,ratio,0);
    await move({width:original.width*2});
    await change(17,1,0);
  }else if(scenario==='PF-06'){
    await manual(current,number(18));
    await show(number(18));
    current=await query(read,false);
    check(current.box,.925,20);
    steps.push(current);
    record();
    assert.deepEqual(current.box.lines.map(l=>l.end),[17,18]);
    await change(41);
    assert.deepEqual(current.native.lines.map(l=>l.end),[21,41]);
    const boundary=current.native.lines[0].end;
    const editor=ui(owner+' [data-slide-inline-editor]');
    await evaluate(ui(owner)+'.focus({preventScroll:true})');
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'F2',code:'F2',windowsVirtualKeyCode:113});
    await until(()=>evaluate('document.activeElement==='+editor),'text caret after reopen');
    const selections=[];
    for(const offset of [boundary-1,boundary]){
      const line=JSON.stringify('[data-slide-line="'+(offset<boundary?0:boundary)+'"]');
      const point=await until(()=>evaluate('(()=>{const n='+editor+';const r=n?.querySelector('+line+');if(!r)return;const g=r.getBoundingClientRect();return {x:g.x+g.width*('+offset+'-Number(r.dataset.slideLine)+.23)/r.textContent.length,y:g.y+.5*g.height}})()'),'line at '+offset);
      for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{type,...point,clickCount:1,button:'left'});
      const selection=await evaluate('(()=>{const s=document.getSelection(),run=s.anchorNode?.parentElement.closest("[data-slide-text-offset]");return {collapsed:s.isCollapsed,offset:Number(run?.dataset.slideTextOffset)+s.anchorOffset}})()');
      selections.push({offset,point,selection});
      writeFileSync(join(savedChecklistSamples,'selection.json'),JSON.stringify(selections,null,2));
      assert.deepEqual(selection,{offset,collapsed:true});
    }
    await shot('line-break-selection');
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
    await until(()=>evaluate('!'+editor),'leave text caret');
    await change(17,.925,0);
    await change(16,1,0);
  }else if(scenario==='PF-07'){
    await commit({kind:'presentation.setShapeStyle',...where,fill:{color:'#426FB7'}},changed,.85,20);
    await commit({kind:'presentation.setTextBoxProperties',...where,properties:{leftInset:35}},changed);
    assert.ok(current.box.scale<.85);
  }else if(scenario==='PF-08'){
    await change(40);
    await change(41,.7,20);
    assert.deepEqual(current.box.lines,steps[0].box.lines);
    assert.deepEqual(current.reply.content.pptx.shape.bounds,original);
  }else if(scenario==='PF-09'){
    await move({height:120*12700},1,0);
    await move({height:73*12700},.925,10);
    assert.deepEqual(current.box.lines,steps[0].box.lines);
  }else if(scenario==='PF-10'){
    await commit({kind:'presentation.setNotesText',slideId:'256',paragraphs:[{runs:[{text:'Notes 41'}]}]},changed,1,10);
    await change(42);
    await change(41,1,10);
  }else if(scenario==='PF-12'){
    assert.equal(original.height,1028700);
    assert.equal(current.native.requiredHeight,original.height);
    assert.equal(current.box.requiredHeight,1107996);
    await change(40);
  }else if(scenario.startsWith('PF-15')){
    const before=await status();
    await manual(current,number(18));
    if(scenario==='PF-15-stable')await new Promise(resolve=>setTimeout(resolve,1100));
    await ctx.saveDocument();
    const saved=await status();
    assert.equal(saved.cursor,before.cursor+1);
    const output=join(ctx.project,interopFixtures[0]);
    const bytes=readFileSync(output);
    await new Promise(resolve=>setTimeout(resolve,1100));
    const idle=await status();
    assert.equal(idle.historyNode,saved.historyNode);
    assert.equal(idle.revision,saved.revision);
    assert.deepEqual(readFileSync(output),bytes);
    const verified=await query(read,false);
    assert.equal(verified.value,number(18));
    check(verified.box,.925,20);
    await hit('undo after save','.office-quick-actions button[aria-label="撤销"]:enabled');
    await show(number(17));
    const undone=await query(read,false);
    check(undone.box,.925,0);
    await hit('redo saved change','.office-quick-actions button[aria-label="重做"]:enabled');
    await show(number(18));
    const restored=await query(read,false);
    check(restored.box,.925,20);
    assert.equal((await status()).dirty,false);
    writeFileSync(join(savedChecklistSamples,'save.json'),JSON.stringify({before,saved,idle,verified,undone,restored},null,2));
  }else if(scenario==='PF-13'){
    assert.equal(current.box.uncontainedRanges.length,0);
    assert.equal(current.box.lineCount,6);
    await change(1280,.25,20);
    assert.ok(current.box.fitExhausted && current.box.uncontainedRanges.length);
    for(const n of [320,1280]){
      const paragraphs=Array.from({length:n/80},()=>({runs:[{text:number(80),fontFamily:'Courier New',fontSize:24}]}));
      await commit({kind:'presentation.setShapeText',...where,paragraphs},
        paragraphs.map(p=>p.runs[0].text).join('\n'),.25,20);
      assert.equal(current.box.fitExhausted,n===1280);
      assert.equal(current.box.uncontainedRanges.length>0,n===1280);
    }
    await commit({kind:'presentation.setShapeText',...where,paragraphs:[{runs:[{text:number(8),fontFamily:'Courier New',fontSize:24}]}]},number(8),1,0);
  }
  await shot('fit-after-reopen');
  if((await status()).dirty)await ctx.saveDocument();
  assert.equal((await status()).dirty,false);
  copyFileSync(join(ctx.project,interopFixtures[0]),join(savedChecklistSamples,'continued.pptx'));
  console.log('Fit verified',scenario,steps.length);
}
