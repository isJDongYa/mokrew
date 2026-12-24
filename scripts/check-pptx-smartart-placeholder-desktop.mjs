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
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';
import { checkPptxMasterSlotsDesktop, pptxMasterDesignFixtures } from './check-pptx-master-design-desktop.mjs';

export const pptxDiagramSlotFixtures=pptxMasterDesignFixtures;
const page='.office-center .slide-surface[data-document-page="2"]:not([hidden])';
const picker='.pptx-diagram-picker ';
const field='.office-properties:not([hidden]) .office-slide-diagram-pane input[aria-label="节点文字"]';
const slot='[data-slide-content-placeholder=dgm]';
const button='button[data-slide-placeholder-insert=diagram]';

export async function checkPptxDiagramSlotDesktop(context) {
  const {call,evaluate,ui,hit,mouseClick,mousePoint,project,reopenSavedOffice,saveDocument,savedChecklistSamples,shot,passed,until,waitForForm}=context;
  const g=pptxGuideDesktopDriver(context);
  const name=pptxDiagramSlotFixtures[0], path=join(project,name);
  const navigate=async()=>{
    await hit('open slide 2','.office-nav [data-slide-number="2"]');
    await g.wait(page,'authoring slide 2');await g.nextFrame();
  };
  if(process.env.MOKREW_PPTX_SLOT_SOURCE) {
    copyFileSync(process.env.MOKREW_PPTX_SLOT_SOURCE,path);
    await context.resize(1740,1100);
    await g.open(name);
    await navigate();
  } else await checkPptxMasterSlotsDesktop(context);
  const slide=async()=>(await g.deck()).slides[1];
  const source=await slide();
  const target=source.elements.find(e=>e.placeholder?.type==='dgm');
  assert.equal(target.type,'shape');
  const inspect=async()=>{
    const current=await slide();
    assert.deepEqual(current.elements.map(e=>e.id),source.elements.map(e=>e.id));
    const value=current.elements.find(e=>e.id===target.id);
    assert.deepEqual(value.placeholder,target.placeholder);
    assert.deepEqual(value.placeholderSources.layout,target.placeholderSources.layout);
    assert.deepEqual(value.placeholderSources.master,target.placeholderSources.master);
    return {type:value.type,bounds:value.bounds,labels:value.diagram?.labels,order:value.diagram?.semanticOrder};
  };
  const log=[];
  const paint=async()=>{
    const rev=String((await g.status()).revision);
    await until(()=>evaluate(ui(page)+'?.dataset.documentRevision==='+JSON.stringify(rev)),'show current slide revision');
    await g.nextFrame();
  };
  const step=async(key,run,verify)=>{
    const old=await g.status(),before=await inspect();
    await run();
    await until(async()=>(await g.status()).revision!==old.revision,key);
    await paint();
    const after=await inspect();
    assert.equal((await g.status()).cursor,old.cursor+1);
    await verify(before,after);
    await shot('pptx-K15-'+key);
    for(const [label,expected] of [['撤销',before],['重做',after]]){
      const rev=(await g.status()).revision;
      await g.history(label);
      await until(async()=>(await g.status()).revision!==rev,key+' '+label);
      await paint();
      assert.deepEqual(await inspect(),expected);
    }
    log.push({key,before,after});
  };
  const shape=page+' [data-slide-shape="'+target.id+'"]';
  const icon=page+' '+slot+' '+button;
  await g.wait(icon,'show SmartArt content icon');
  assert.equal(await evaluate(ui(page+' '+slot)+'.querySelectorAll("button[data-slide-placeholder-insert]").length'),1);
  const before=readFileSync(path),initial=await g.status();
  await mouseClick(icon);
  await g.wait(picker+'form','choose diagram from empty placeholder');
  await mouseClick(picker+'button[aria-label="取消"]');await waitForForm();
  assert.equal((await g.status()).revision,initial.revision);
  await step('insert',async()=>{
    await mouseClick(icon);await g.wait(picker+'form','diagram options');
    await mouseClick(picker+'[data-diagram-template=process]');
    await evaluate(ui(picker+'input')+'.select()');
    await call('Input.insertText',{text:'待复核'});
    await mouseClick(picker+'button[type=submit]');await waitForForm();
  },async(_,after)=>{
    assert.equal(after.type,'diagram');
    assert.equal(after.labels[0],'待复核');
    assert.deepEqual(after.bounds,target.bounds);
    assert.equal(await evaluate('Boolean('+ui(icon)+')'),false);
  });
  const node=shape+' button[data-slide-diagram-node="'+(await inspect()).order[0]+'"]';
  await g.wait(node,'native SmartArt node');
  const pt=await mousePoint(node);
  for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{type,...pt,button:'right',buttons:type==='mousePressed'?2:0,clickCount:1});
  await g.wait('[role=menuitem][aria-label="编辑文字"]','node command');
  await mouseClick('[role=menuitem][aria-label="编辑文字"]');
  await g.wait(field,'edit selected SmartArt node');
  assert.equal(await evaluate(ui(field)+'.value'),'待复核');
  await step('node',async()=>{
    await evaluate(ui(field)+'.select()');await call('Input.insertText',{text:'已复核'});
    await evaluate(ui(field)+'.form.requestSubmit()');
  },async(before,after)=>assert.deepEqual(after,{...before,labels:['已复核',...before.labels.slice(1)]}));
  await evaluate(ui(shape)+'.focus()');
  await step('move',async()=>{
    for(const type of ['rawKeyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'ArrowLeft',code:'ArrowLeft',windowsVirtualKeyCode:37});
  },async(before,after)=>assert.ok(after.bounds.x<before.bounds.x));
  await g.tab('开始');
  await step('reset',()=>g.tool('重置占位符位置'),async(before,after)=>{
    assert.deepEqual(after,{...before,bounds:target.bounds});
  });
  const final=await inspect();
  await saveDocument();
  const output=readFileSync(path),original=unzipSync(before),archive=unzipSync(output);
  const changed=Object.keys(archive).filter(k=>!original[k]||Buffer.compare(archive[k],original[k]));
  assert.ok(!changed.some(k=>k.includes('slideLayouts/')||k.includes('slideMasters/')));
  assert.ok(changed.filter(k=>/^ppt\/diagrams\/.+\.xml$/u.test(k)).length>=5);
  await reopenSavedOffice(name,'.slide-surface:not([hidden])');
  await hit('resume authoring after reopen','.document-mode[aria-label="编辑"]');
  await g.wait('.document-mode[aria-label="只读"]:not([aria-busy])','edit reopened slide');
  await navigate();await paint();
  assert.deepEqual(await inspect(),final);
  await g.wait(node,'reopen SmartArt node');
  await shot('pptx-K15-cold');
  if(savedChecklistSamples) {
    copyFileSync(path,join(savedChecklistSamples,'smartart-slot.pptx'));
    writeFileSync(join(savedChecklistSamples,'smartart-slot.json'),JSON.stringify({
      file:name,slidePart:source.partPath,placeholder:target.placeholder,inheritance:target.placeholderSources,changed,log,final,
    },null,2));
  }
  passed('U-K15');
}
