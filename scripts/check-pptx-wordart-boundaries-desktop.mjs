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
import {readFileSync,writeFileSync,copyFileSync} from 'node:fs';
import {join} from 'node:path';
import {createCanvas,loadImage} from '@napi-rs/canvas';
import {pptxGuideDesktopDriver} from './check-pptx-slide-guides-desktop.mjs';
import {file,commands,describe,reopen,sha} from './check-pptx-wordart-boundaries.mjs';

export const wordArtBoundaryFixtures=[file];
const paper='.document-body .slide-surface[data-document-page="1"]:not([hidden])';
const drawing=paper+' [data-slide-text-object="slide:741"]';

function sample(node){
  const svg=node.querySelector('[data-slide-word-art]'),art=svg.querySelector('g text');
  const tspan=art.querySelector('tspan'),font=getComputedStyle(tspan);
  const base=svg.querySelector('defs path'),m=art.getScreenCTM();
  const body=node.querySelector(':scope > .office-slide-geometry > path[d]');
  const transform=body.getScreenCTM(),h=body.ownerSVGElement.viewBox.baseVal.height;
  function hit(p) {
    const target=document.elementFromPoint(p.x,p.y);
    return {x:p.x,y:p.y,hit:target?.closest('[data-slide-text-object]')===node,tag:target?.tagName};
  }
  function test(x,y){
    const p=new DOMPoint(x,y);
    return {inside:body.isPointInFill(p),...hit(p.matrixTransform(transform))};
  }
  const chars=Array.from({length:art.getNumberOfChars()},(_,i)=>{
    const b=art.getExtentOfChar(i),center=new DOMPoint(b.x+b.width/2,b.y+b.height/2);
    return {i,letter:art.textContent[i],index:art.getCharNumAtPosition(center),angle:art.getRotationOfChar(i),
      local:[center.x,center.y],...hit(center.matrixTransform(m))};
  });
  return {text:art.textContent,rect:node.getBoundingClientRect().toJSON(),ink:art.getBoundingClientRect().toJSON(),
    font:font.fontFamily,fontSize:font.fontSize,inkColor:font.fill,glyphLength:art.getComputedTextLength(),
    path:base.getAttribute('d'),outline:body.getAttribute('d'),aligned:art.querySelector('textPath').getAttribute('href')==='#'+base.id,
    chars,points:[test(7400000,1500000),test(3300000,3000000),test(.08*h,.08*h),test(.3*h,.3*h),test(-.06*h,.35*h)]};
}

export async function checkWordArtBoundariesDesktop(ctx){
  const {host,evaluate,ui,activeDocument,until,resize,saveDocument,reopenSavedOffice,savedChecklistSamples:out,project,call}=ctx;
  const {drawing:readDrawing,status,open,edit,painted,nextFrame,history}=pptxGuideDesktopDriver(ctx);
  const build=sha(readFileSync(join(process.env.MOKREW_DOCUMENT_TREE??'dist/tree','tree-lock.json')));
  const report={build,file,original:sha(readFileSync(join(project,file))),frames:[]};
  const record=()=>writeFileSync(join(out,'measurements.json'),JSON.stringify(report,null,2)+'\n');
  async function transition(action){
    const {revision}=await status();
    if(typeof action==='string')await history(action);
    else await host.runtime.dispatch('document.command',{id:await activeDocument(),revision,command:action});
    await until(async()=>(await status()).revision!==revision,'new art revision');
    await painted();
  }
  async function inkCoverage(scene,label){
    const {ink,rect}=scene;
    const {data}=await call('Page.captureScreenshot',{format:'png'});
    const png=Buffer.from(data,'base64'),bmp=await loadImage(png);
    const name=label+'.png';
    writeFileSync(join(out,name),png);
    const context=createCanvas(bmp.width,bmp.height).getContext('2d');
    context.drawImage(bmp,0,0);
    const rgba=context.getImageData(0,0,bmp.width,bmp.height).data;
    const near=(x,y,rgb)=>rgb.every((p,i)=>Math.abs(rgba[(y*bmp.width+x)*4+i]-p)<6);
    const full=(x,y,rgb)=>[[0,0],[-2,0],[2,0],[0,-2],[0,2],[-1,-1],[1,1],[-1,1],[1,-1]].every(([dx,dy])=>near(x+dx,y+dy,rgb));
    // Score only full-colour interior samples outside the native shape.
    // Anti-aliased edges mix page and glyph paint and are not a stable oracle.
    const sets=[[],[]];
    for(let y=Math.ceil(ink.top)+2;y<rect.top-5;y+=3)for(let x=Math.ceil(ink.left)+2;x<ink.right-2;x+=3){
      if(full(x,y,[148,39,112]))sets[0].push([x+.5,y+.5]);
      if(full(x,y,[203,233,242]))sets[1].push([x+.5,y+.5]);
    }
    function hits(node,probes){
      return probes.map(points=>points.filter(([x,y])=>document.elementFromPoint(x,y)?.closest('[data-slide-text-object]')===node).length);
    }
    const [on,off]=await evaluate('('+hits.toString()+')('+ui(drawing)+','+JSON.stringify(sets)+')');
    const [inside,blank]=sets.map(dots=>dots.length);
    const point=sets[0][Math.floor(inside/2)];
    const result={name,sha:sha(png),inside,blank,on,off,point};
    console.log(label,inside,blank,on,off);
    assert.ok(inside>70&&blank>180);
    assert.equal(on,inside);assert.equal(off,0);
    return result;
  }
  async function glyphFonts(){
    const {root}=await call('DOM.getDocument',{depth:0});
    const {nodeIds}=await call('DOM.querySelectorAll',{nodeId:root.nodeId,selector:drawing+' [data-slide-word-art] g tspan'});
    const fonts=[];
    for(const nodeId of nodeIds)fonts.push(...(await call('CSS.getPlatformFontsForNode',{nodeId})).fonts);
    return fonts;
  }
  async function measure(step,phase){
    await until(()=>evaluate('!!'+ui(drawing+' [data-slide-word-ink]')),'visible art ink is mounted');
    await nextFrame();
    const state=describe(await readDrawing('741'),step);
    const scene=await evaluate('('+sample.toString()+')('+ui(drawing)+')');
    const frame={step,phase,scene,state};
    report.frames.push(frame);record();
    assert.equal(scene.path,state.path);assert.equal(scene.outline,state.outline);assert.equal(scene.text,state.text);
    assert.equal(scene.aligned,true);assert.equal(scene.chars.length,state.text.length);
    assert.ok(Math.abs(scene.chars[0].angle-scene.chars.at(-1).angle)>12);
    assert.equal(scene.font.split(',')[0].replaceAll('"',''),state.font);
    assert.equal(scene.fontSize,'58px');assert.equal(scene.inkColor,'rgb(148, 39, 112)');
    assert.deepEqual(scene.points.map(p=>p.inside),[step===0,step!==0,step<5,true,false]);
    assert.deepEqual(scene.points.map(p=>p.hit),scene.points.map(p=>p.inside));
    if(!['undo','redo'].includes(phase)){
      frame.platform=await glyphFonts();
      console.log(step,phase,scene.glyphLength,JSON.stringify(frame.platform));
      assert.equal(frame.platform.reduce((n,f)=>n+f.glyphCount,0),state.text.length);
      assert.ok(frame.platform.every(f=>f.familyName===state.font));
      frame.coverage=await inkCoverage(scene,'ink-'+step+'-'+phase);
      record();
    }
    return frame;
  }
  async function editOverhang(point){
    const [x,y]=point;
    const {revision}=await status();
    for(const clickCount of [1,2])for(const type of ['mousePressed','mouseReleased']){
      await call('Input.dispatchMouseEvent',{type,x,y,button:'left',buttons:type==='mousePressed'?1:0,clickCount});
    }
    const editor=drawing+' textarea.document-inline-input';
    await until(()=>evaluate('!!'+ui(editor)),'double click on the painted overhang enters inline text');
    const original=await evaluate(ui(editor)+'.value');
    assert.equal(original,'North Intake');
    await ctx.shot('word-edit-overhang');
    await evaluate(ui(editor)+'.select()');
    await call('Input.insertText',{text:'South Intake'});
    const value=await evaluate(ui(editor)+'.value');
    assert.equal(value,'South Intake');
    for(const type of ['rawKeyDown','keyUp']){
      await call('Input.dispatchKeyEvent',{type,key:'Enter',code:'Enter',windowsVirtualKeyCode:13});
    }
    await until(async()=>(await status()).revision!==revision,'commit native inline text');
    await painted();
    report.inline={x,y,original,value,revision:(await status()).revision};
    // Selection handles intentionally win over ink. Check them separately
    // before sampling the text against the unobstructed page.
    const adjust=drawing+' .office-slide-adjustment-handles [data-adjustment-handle="0"]';
    await until(()=>evaluate('!!'+ui(adjust)),'editable geometry adjustment');
    function controls(node){
      const p=node.querySelector(':scope > .office-slide-geometry > path[d]');
      const at=new DOMPoint(1290900,0).matrixTransform(p.getScreenCTM());
      const target=selector=>{
        const el=node.querySelector(selector),box=el.getBoundingClientRect();
        const x=box.x+box.width/2,y=box.y+box.height/2;
        return {x,y,hit:el.contains(document.elementFromPoint(x,y))};
      };
      const handle=target('[data-adjustment-handle="0"]');
      return {handle,rotation:target('.office-slide-rotate-handle'),error:Math.hypot(handle.x-at.x,handle.y-at.y)};
    }
    report.controls=await evaluate('('+controls.toString()+')('+ui(drawing)+')');
    record();
    assert.ok(report.controls.handle.hit&&report.controls.rotation.hit&&report.controls.error<1);
    await ctx.shot('word-geometry-controls');
    const r=await evaluate(ui(paper)+'.getBoundingClientRect().toJSON()');
    for(const type of ['mousePressed','mouseReleased']){
      await call('Input.dispatchMouseEvent',{type,x:r.x+15,y:r.y+15,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
    }
    await until(()=>evaluate('!'+ui(drawing+'.office-active-object')),'deselect the object before independent ink checks');
  }
  async function passive(selector,label){
    const art=selector+' [data-slide-word-art]';
    await until(()=>evaluate('!!'+ui(art+' g text')),'show '+label+' art');
    await nextFrame();
    const state=await evaluate('({ink:!!'+ui(art+' [data-slide-word-ink]')+',text:'+ui(art+' g text')+'.textContent})');
    assert.deepEqual(state,{ink:false,text:'South Intake'});
    report[label]=state;record();
    await ctx.shot('word-'+label);
  }
  await resize(1660,1020);
  await open(file);
  await call('DOM.enable');await call('CSS.enable');
  const stages=[await measure(0,'start')];
  for(const [i,command] of commands.entries()){
    if(command.kind==='presentation.replaceText')await editOverhang(stages.at(-1).coverage.point);
    else await transition(command);
    const current=await measure(i+1,'apply');
    await transition('撤销');const undo=await measure(i,'undo');
    assert.deepEqual(undo.state,stages[i].state);
    await transition('重做');const redo=await measure(i+1,'redo');
    assert.deepEqual(redo.state,current.state);
    assert.ok(Math.abs(redo.scene.glyphLength-current.scene.glyphLength)<.5);
    stages.push(current);
  }
  assert.ok(Math.abs(stages[6].scene.glyphLength-stages[5].scene.glyphLength)>10);
  assert.ok(Math.abs(stages[1].scene.chars[0].y-stages[0].scene.chars[0].y)>8);
  await saveDocument();
  copyFileSync(join(project,file),join(out,'word.pptx'));
  const bytes=readFileSync(join(out,'word.pptx'));
  report.saved={output:sha(bytes),...await reopen(bytes,commands.length)};record();
  await reopenSavedOffice(file,paper);await edit();
  const cold=await measure(commands.length,'reopen');
  assert.deepEqual(cold.state,stages.at(-1).state);
  await pptxGuideDesktopDriver(ctx).present();
  await passive('.office-slideshow[open] .office-slideshow-stage','show');
  await ctx.hit('close slide show','.office-slideshow[open] button[aria-label="关闭"]');
  await ctx.hit('enter read mode','button.document-mode[aria-label="只读"]');
  await passive(paper,'reading');
  await call('CSS.disable');
  record();
}
