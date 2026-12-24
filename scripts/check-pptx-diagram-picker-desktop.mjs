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
import { createHash } from 'node:crypto';
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';
import { pptxDiagramCreateFixtures } from './check-pptx-diagram-create-desktop.mjs';
export { pptxDiagramCreateFixtures };

const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const panel='.pptx-diagram-picker';
const page=n=>'.document-body .slide-surface[data-document-page="'+n+'"]:not([hidden])';
const shape=(n,id)=>page(n)+' [data-slide-shape="'+id+'"]';
const button=label=>'button[aria-label="'+label+'"]';
const categories=['list','process','cycle','hierarchy','relationship','matrix','pyramid','picture'];
const sample=pptxDiagramCreateFixtures[0];

export async function checkPptxDiagramPickerDesktop(context) {
  const {evaluate,activeDocument,host,call,hit,mouseClick,ui,until,shot,resize,project,savedChecklistSamples,
    openOffice,reopenSavedOffice,saveDocument,waitForForm,passed}=context;
  const {history,deck,status,wait,tab,nextFrame}=pptxGuideDesktopDriver(context);
  const source=join(project,sample),initial=readFileSync(source);
  const records=[];
  const elements=async n=>(await deck()).slides[n-1].elements;
  const read=async(n,id)=>{
    const result=await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'pptx-agent-ast',
      selector:{scope:'diagram',page:n,shapeId:id,detail:true,limit:80}});
    assert.equal(result.content.revision,result.document.astRevision);
    const {layout,nodes,connections,sourceParts}=result.content.pptx;
    const semantic=nodes.items.map(item=>({id:item.id,text:item.text,editable:item.editable}));
    assert.ok(semantic.length>=2 && semantic.every(item=>item.editable));
    assert.equal(connections.items.filter(item=>item.type==='parOf').length,semantic.length);
    return {layout,semantic,edges:connections.items,sourceParts};
  };
  const paint=async n=>{
    const rev=String((await status()).revision);
    await until(()=>evaluate(ui(page(n))+'?.dataset.documentRevision==='+JSON.stringify(rev)),'paint slide '+n);
    await nextFrame();
  };
  const edit=async()=>{
    await hit('enter native diagram editor','.document-mode[aria-label="编辑"]');
    await wait('.document-mode[aria-label="只读"]:not([aria-busy])','ready');
    await hit('show the first slide after editing or reopening','.office-nav [data-slide-number="1"]');
    await paint(1);
  };
  const confirm=async(n,revision,label)=>{
    await until(async()=>(await status()).revision!==revision,'apply '+label);
    await paint(n);
  };
  const reverse=async(n,check)=>{
    const old=await status();
    await history('撤销');await confirm(n,old.revision,'undo');
    assert.equal((await status()).cursor,old.cursor-1);
    await check(false);
    const before=await status();
    await history('重做');await confirm(n,before.revision,'redo');
    assert.equal((await status()).cursor,old.cursor);
    await check(true);
  };
  const ribbon='.document-ribbon:not([hidden]) ';
  const tool=async caption=>{
    await nextFrame();
    const selector=button(caption)+':not(:disabled)';
    const group=await until(()=>evaluate('(()=>{const item='+ui(ribbon+selector)+'?.closest(".office-tool-group");'+
      'const mode=item?.closest("[data-office-group]")?.dataset.officeGroup;return mode&&{mode,label:item.getAttribute("aria-label")}})()'),caption);
    if(group.mode==='compact') await mouseClick(ribbon+'.office-group-trigger[aria-label="'+group.label+'"]');
    if(group.mode==='hidden') {
      await mouseClick(ribbon+button('更多功能组')+':not([hidden])');
      await mouseClick('[role=menuitem][aria-label="'+group.label+'"]');
    }
    await mouseClick((group.mode==='inline'?ribbon:'.office-group-popup ')+selector);
  };
  const open=async()=>{
    await tab('插入');
    await tool('新建图示');
    await wait(panel+' .pptx-diagram-preview svg','new diagram preview');
  };
  const choose=async name=>{
    await mouseClick(panel+' [data-diagram-category="'+name+'"]');
    await mouseClick(panel+' [data-diagram-template="'+name+'"]');
    await wait(panel+' [data-diagram-preview="'+name+'"] svg','preview '+name);
  };
  const reference=async()=>evaluate('(()=>{const p='+ui(panel)+';return {graphic:p.querySelector(".pptx-diagram-preview").innerHTML,'+
    'heading:p.querySelector("strong").textContent,help:p.querySelector(".pptx-diagram-help").textContent}})()');
  await resize(1820,1120);
  await openOffice(sample,page(1));
  await edit();
  const beforePicker=await status();
  await open();
  assert.equal(await evaluate(ui(panel)+'.querySelectorAll("[data-diagram-template]").length'),8);
  assert.equal((await reference()).heading,'基本列表');
  await shot('pptx-diagramPicker-all');
  const menu=[];
  for(const category of categories) {
    await choose(category);
    const {graphic,heading,help}=await reference();
    menu.push({category,graphic:sha(graphic),heading,help});
    assert.equal(await evaluate(ui(panel+' button[type="submit"]')+'.disabled'),category==='picture');
    await shot('pptx-diagramPicker-'+category);
  }
  for(const key of ['graphic','heading','help']) assert.equal(new Set(menu.map(item=>item[key])).size,8);
  await mouseClick(panel+' '+button('取消'));
  await waitForForm();
  assert.equal((await status()).revision,beforePicker.revision);
  assert.equal((await status()).cursor,beforePicker.cursor);
  for(const [index,category] of categories.entries()) {
    const image=category==='picture',n=image?2:1;
    if(image) {
      await hit('show captioned pictures','.office-nav [data-slide-number="2"]');
      await paint(2);
      await hit('choose left picture',shape(2,72));
      await evaluate(ui(shape(2,73))+'.dispatchEvent(new MouseEvent("click",{bubbles:true,shiftKey:true}))');
    }
    const before=await status(),original=(await elements(n)).map(s=>[s.id,s.type]);
    await open();await choose(category);
    const seed='方案 '+(index+1);
    if(!image) {
      if(category==='list') await mouseClick(panel+' '+button('添加节点'));
      const old=await reference();
      await evaluate('(()=>{const i='+ui(panel+' input')+';i.focus();i.select()})()');
      await call('Input.insertText',{text:seed});
      await until(()=>evaluate(ui(panel+' .pptx-diagram-preview')+'.textContent.includes('+JSON.stringify(seed)+')'),'live label preview');
      assert.notEqual((await reference()).graphic,old.graphic);
    }
    assert.equal(await evaluate(ui(panel+' button[type="submit"]')+'.disabled'),false);
    await mouseClick(panel+' button[type="submit"]');
    await waitForForm();
    await confirm(n,before.revision,'insert '+category);
    assert.equal((await status()).cursor,before.cursor+1);
    const added=(await elements(n)).findLast(s=>s.type==='diagram');
    const id=added.id;
    const initialGraph=await read(n,id);
    if(image) {
      assert.deepEqual(initialGraph.semantic.map(s=>s.text),['Intake status indicator','Discharge runner & valves']);
      assert.equal(added.diagram.drawing.filter(item=>item.fill?.kind==='image').length,2);
    } else assert.equal(initialGraph.semantic[0].text,seed);
    assert.ok(initialGraph.layout.id);
    const marker=page(n)+' [data-slide-diagram="'+id+'"]';
    await wait(marker,'paint '+category);
    await shot('pptx-diagramPicker-'+category+'-inserted');
    await reverse(n,async redo=>{
      if(redo) assert.deepEqual(await read(n,id),initialGraph);
      else assert.deepEqual((await elements(n)).map(s=>[s.id,s.type]),original);
    });
    await hit('select new diagram',shape(n,id));
    await tab('图示设计');
    await tool('编辑图示文字');
    const form='.form-popover form';
    await wait(form,'open diagram node editor');
    const revised=seed+' 已校';
    const nodeId=initialGraph.semantic.at(-1).id;
    const rev=(await status()).revision;
    await evaluate('(()=>{const f='+ui(form)+';f.querySelector("[aria-label=节点]").value='+JSON.stringify(nodeId)+
      ';f.querySelector("[aria-label=文字]").value='+JSON.stringify(revised)+';f.requestSubmit()})()');
    await waitForForm();
    await confirm(n,rev,'edit '+category);
    const graph=await read(n,id);
    assert.deepEqual(graph.edges,initialGraph.edges);
    assert.equal(graph.semantic.at(-1).text,revised);
    await reverse(n,async redo=>assert.deepEqual(await read(n,id),redo?graph:initialGraph));
    const screen=await evaluate(ui(marker)+'.textContent');
    assert.ok(screen.includes(revised),screen);
    records.push({category,n,id,graph});
  }
  assert.equal(new Set(records.map(item=>item.graph.layout.id)).size,8);
  await saveDocument();
  const bytes=readFileSync(source),parts=unzipSync(bytes);
  for(const {graph} of records) for(const path of Object.values(graph.sourceParts)) assert.ok(parts[path],path);
  await reopenSavedOffice(sample,'.slide-surface:not([hidden])');
  await edit();
  for(const {n,id,graph} of records) assert.deepEqual(await read(n,id),graph);
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(source,join(savedChecklistSamples,'diagramPicker.pptx'));
    writeFileSync(join(savedChecklistSamples,'diagramPicker.json'),JSON.stringify({sample,input:sha(initial),output:sha(bytes),menu,records},null,2));
  }
  passed('U-D09','U-D10');
}
