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
import assert from 'node:assert/strict';
import {join} from 'node:path';
import {readFileSync,writeFileSync} from 'node:fs';
import {pathToFileURL} from 'node:url';
import {selectSlideText,commitSlideText} from './check-pptx-text-input.mjs';

const name='arch07-input-b0d15b5a6861.pptx';
export const measureSamples=[name];
const sha=b=>createHash('sha256').update(b).digest('hex');
const page='.document-body .slide-surface[data-document-page="1"]:not([hidden])';
const text='i'.repeat(23)+'0123456789'+'i'.repeat(13);
const font='Slide arrival 417';
const address={slideId:'256',shapeId:'3'};

export async function checkMeasurement(ctx) {
  const {project,tree,call,openOffice,hit,until,resize,activeDocument,host,ui,evaluate,shot,savedChecklistSamples:out}=ctx;
  const {createPptxDocumentSession:open}=await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const path=join(project,name),data=readFileSync(path);
  const draft=open(path,data);
  const report={source:sha(data),name,build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),views:[]};
  try{
    draft.apply({kind:'presentation.setShapeText',...address,paragraphs:[{runs:[{text,fontFamily:font,fontSize:24}]}]});
    const trial=draft.preview({view:'presentation-text-fit',command:{kind:'presentation.setShapeText',...address,
      shapeId:'5',paragraphs:[{runs:[{fontFamily:font,fontSize:24,text:'Protect fallback'}]}]}});
    assert.ok(trial.proposed.temporary && !trial.combined);
    report.trial=trial;
    const bytes=draft.serialize();
    writeFileSync(path,bytes);writeFileSync(join(out,'measurement.pptx'),bytes);
    report.input=sha(bytes);
  }finally{draft.close()}
  const save=()=>writeFileSync(join(out,'measurement.json'),JSON.stringify(report,null,2));
  const shape=page+' [data-slide-shape="3"]';
  const box=ui(shape+' > .slide-text-box');
  const settle=()=>evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true)))))');
  await resize(1650,1020);await openOffice(name,page);
  await hit('edit text','.document-mode[aria-label="编辑"]');
  const id=await activeDocument();
  const status=()=>host.runtime.dispatch('document.status',{id});
  await until(async()=>(await status()).mode==='edit'&&await evaluate('Boolean('+box+'?.offsetWidth)'),'live slide');
  const original=await status();
  const session=host.runtime.tree.startById('mokrew.document.pptx').get(id).native;
  const ast=session.ast();
  const author=()=>ast.presentation.slides[0].elements.find(s=>s.id==='3');
  report.bounds=author().bounds;
  const snapshot=async(label)=>{
    await settle();
    const state=await evaluate(`(()=>{
      const box=${box},run=box.querySelector('[data-slide-text-offset="0"]');
      const node=run.firstChild;
      const coords=[];
      for(let i=0;i<node.length;i++){
        const r=document.createRange();r.setStart(node,i);r.setEnd(node,i+1);
        const b=r.getBoundingClientRect();
        coords.push([b.x,b.y,b.width,b.height]);
      }
      const selection=window.getSelection();
      return {scale:+box.style.getPropertyValue('--slide-text-scale'),coords,font:getComputedStyle(run).fontFamily,
        selected:[selection.anchorOffset,selection.focusOffset,selection.toString()],dpr:devicePixelRatio,
        viewport:[innerWidth,innerHeight],missing:run.dataset.slideFontMissing,substitute:run.dataset.slideFontSubstitute,
        clipped:box.hasAttribute('data-slide-text-clipped'),exhausted:box.hasAttribute('data-slide-fit-exhausted'),
        indicator:!!${ui(shape+' .slide-text-overflow:not([hidden])')},broken:box.hasAttribute('data-slide-fit-unavailable')};
    })()`);
    assert.equal(session.ast(),ast);
    assert.equal((await status()).cursor,original.cursor);
    assert.equal(sha(readFileSync(path)),report.input);
    assert.equal(state.coords.length,text.length);
    console.log(label,state.scale,state.dpr,state.missing,state.selected);
    report.views.push({label,state});save();
    return state;
  };
  const before=await snapshot('substitute');
  assert.equal(before.missing,font);
  assert.ok(before.substitute);
  await shot('substitute');
  report.loaded=await evaluate(`(async()=>{
    const face=new FontFace(${JSON.stringify(font)},'local("Courier New")');
    const finished=new Promise(resolve=>document.fonts.addEventListener('loadingdone',ev=>
      resolve(ev.fontfaces.map(f=>[f.family,f.status])),{once:true}));
    document.fonts.add(face);
    await face.load();
    return finished;
  })()`);
  await until(()=>evaluate('!'+ui(shape+' [data-slide-font-missing]')),'recognize loaded face');
  const loaded=await snapshot('loaded');
  assert.notEqual(before.scale,loaded.scale);
  assert.notDeepEqual(before.coords,loaded.coords);
  assert.ok(loaded.scale>0 && loaded.scale<1);
  await shot('font-loaded');
  const [width,height]=loaded.viewport;
  try{
    for(const deviceScaleFactor of [1.25,2]){
      await call('Emulation.setDeviceMetricsOverride',{width,height,screenWidth:width,screenHeight:height,deviceScaleFactor,mobile:false});
      await until(()=>evaluate('devicePixelRatio==='+deviceScaleFactor),'changed screen mapping');
      const scaled=await snapshot('device');
      assert.equal(scaled.scale,loaded.scale);
      for(const [i,rect] of scaled.coords.entries())for(const [j,value] of rect.entries())
        assert.ok(Math.abs(loaded.coords[i][j]-value)<1,JSON.stringify([i,j,value,loaded.coords[i][j]]));
    }
  }finally{await call('Emulation.clearDeviceMetricsOverride');await resize(1650,1020)}
  await settle();
  await evaluate(ui(shape)+'.focus({preventScroll:true})');
  for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'F2',code:'F2',windowsVirtualKeyCode:113});
  await until(()=>evaluate('document.activeElement==='+box),'inline selection');
  await evaluate(box+'.dispatchEvent(new Event("slide-text-layout"))');
  await settle();
  await evaluate(selectSlideText(box,18,33));
  const previous=await snapshot('prior');
  assert.equal(previous.selected[2],text.slice(18,33));
  // Fail a single larger probe, then let the production observer retry.
  report.failure=await evaluate(`(()=>{
    const box=${box}, scale=+box.style.getPropertyValue('--slide-text-scale');
    const observed={};
    const getter=Object.getOwnPropertyDescriptor(Element.prototype,'scrollWidth').get;
    const record=e=>{observed.message=e.detail.message};
    box.addEventListener('slide-text-measure-error',record);
    try{
      Object.defineProperty(box,'scrollWidth',{configurable:true,get(){
        const candidate=+box.style.getPropertyValue('--slide-text-scale');
        if(candidate>scale){
          observed.candidate=candidate;
          throw new Error('Interrupted glyph measurement');
        }
        return getter.call(this);
      }});
      box.dispatchEvent(new Event('slide-text-layout'));
    }finally{
      delete box.scrollWidth;
      box.removeEventListener('slide-text-measure-error',record);
    }
    return observed;
  })()`);
  assert.equal(report.failure.message,'Interrupted glyph measurement');
  assert.ok(report.failure.candidate>previous.scale);
  const restored=await snapshot('failure');
  assert.equal(restored.broken,true);
  assert.deepEqual({...restored,broken:false},previous);
  await evaluate(box+'.dispatchEvent(new Event("slide-text-layout"))');
  assert.deepEqual(await snapshot('recovered'),previous);
  await shot('caret-recovered');
  await commitSlideText(ctx);
  await until(()=>evaluate('!'+ui(shape+' [data-slide-inline-editor]')),'dismiss inline view');
  assert.equal((await status()).dirty,false);
  assert.equal(sha(readFileSync(path)),report.input);
  save();
}
