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
import { existsSync, readFileSync, writeFileSync, copyFileSync, mkdirSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const operations='pptx-01-operations-briefing.pptx';
const photos='pptx-23-picture-editing-and-shared-assets.pptx';
const extras=['pptx-02-shapes-groups-and-layering.pptx','pptx-03-text-anchors-and-scripts.pptx','pptx-10-saved-view-and-guides.pptx'];
export const assemblyFixtures=[operations,...extras,photos];
const sha = data=>createHash('sha256').update(data).digest('hex');

export async function checkPptxAssemblyDesktop(ctx) {
  const { tree,project,savedChecklistSamples,openOffice,hit,activeDocument,host,ui,evaluate,resize,shot,until,toggleMax,passed }=ctx;
  const {createPptxDocumentSession:create}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const output=savedChecklistSamples??project;
  const inputHashes = {};
  const describe=(s,zip)=>({
    text:s.elements.map(e=>e.text??''), hidden:s.hidden,colors:s.theme.colors,
    images:s.elements.filter(e=>e.type==='image').map(e=>sha(zip[e.resourceId])),
  });
  const references={};
  for(const name of [operations,photos]){
    const path=join(project,name);
    const initial=readFileSync(path);
    const d=create(path,initial);
    try{
      const slides=d.ast().presentation.slides;
      references[name]=slides.map(s=>describe(s,unzipSync(initial)));
      d.apply({kind:'presentation.addSection',startSlideId:slides[0].id,name:'Review'});
      const bytes=d.serialize();
      writeFileSync(path,bytes);
      inputHashes[name]=sha(bytes);
    }finally{d.close()}
  }
  const surface='.document-body .slide-surface:not([hidden])';
  await resize(1730,1030);
  for(const name of [operations,...extras]){
    await openOffice(name,surface);
    await toggleMax(false);
  }
  await openOffice(photos,surface);
  await hit('edit the current deck','.document-mode[aria-label="编辑"]');
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const ribbon='.document-ribbon:not([hidden]) ';
  await hit('keep an unsaved hidden page in the current AST',ribbon+'[aria-label="隐藏幻灯片"]');
  await until(async()=>(await status()).dirty,'one unsaved change');
  references[photos][0].hidden=true;
  const revision=(await status()).revision;
  const dialog='dialog.pptx-assembly[open]';
  const ctl=label=>dialog+' [aria-label='+JSON.stringify(label)+']';
  const press=label=>hit(label,ctl(label));
  const set=(label,value)=>evaluate('(()=>{const c='+ui(ctl(label))+'; c.value='+JSON.stringify(value)+'; c.dispatchEvent(new Event("input",{bubbles:true}))})()');
  const get=(label,prop)=>evaluate(ui(ctl(label))+'.'+prop);
  const labels=()=>evaluate('Array.from(document.querySelectorAll(".pptx-assembly-row"),node=>node.dataset.presentation)');
  const checked=()=>evaluate('Array.from(document.querySelectorAll(".pptx-assembly-row:has(input:checked)"),node=>node.dataset.presentation)');
  const start=async caption=>{
    await hit('open File',ribbon+'.office-file-menu');
    await hit(caption,'[role=menuitem][aria-label="'+caption+'"]');
    await until(async()=>(await labels()).length===5,'five open presentations');
    assert.deepEqual(await checked(),assemblyFixtures);
  };
  const process=async count=>{
    await press('开始处理');
    const result=await until(()=>evaluate('(()=>{const t='+ui(dialog+' output')+'.textContent;return t && !t.startsWith("正在生成") && t})()'),'assembly results',30000);
    assert.equal(result,'已完成 '+count+' / '+count);
    assert.equal((await status()).revision,revision);
  };
  const records=[];
  const checkFile=(name,sources,sections,dir=project)=>{
    const path=join(dir,name);
    const bytes=readFileSync(path);
    const d=create(path,bytes);
    try{
      const p=d.ast().presentation,zip=unzipSync(bytes);
      assert.deepEqual(p.slides.map(s=>describe(s,zip)),sources);
      assert.deepEqual(p.sections.map(s=>[s.name,s.slideIds.length]),sections);
      assert.deepEqual(p.sections.flatMap(s=>s.slideIds),p.slides.map(s=>s.id));
      const slide=p.slides.at(-1);
      d.apply({kind:'presentation.setSlideHidden',slideId:slide.id,hidden:!slide.hidden});
      const after=d.serialize();
      const editable=create(path,after);
      try {assert.equal(editable.ast().presentation.slides.at(-1).hidden,!slide.hidden)}
      finally {editable.close()}
      records.push({name,sections,sha256:sha(bytes),resaved:sha(after),pages:sources.map(r=>({title:r.text.find(Boolean),hidden:!!r.hidden,images:r.images}))});
      if(savedChecklistSamples)copyFileSync(path,join(output,(dir===project?'':dir.split('/').at(-1)+'-')+name));
    } finally {d.close()}
  };

  await start('文档拆分');
  await press('清空选择');
  assert.deepEqual(await checked(),[]);
  assert.equal(await get('开始处理','disabled'),true);
  await press('移除 '+extras[2]);
  assert.equal((await labels()).length,4);
  const picker='.path-picker[open]';
  const address=ui(picker+' .path-picker-toolbar input');
  async function pick(name){
    await press('添加演示文稿');
    const entry=ui(picker+' .path-picker-row[data-path='+JSON.stringify(join(project,name))+']');
    await until(()=>evaluate('Boolean('+address+')'),'open native file selector');
    await evaluate('(()=>{const input='+address+';input.value='+JSON.stringify(project)+';input.form.requestSubmit()})()');
    await until(()=>evaluate('Boolean('+entry+' && '+address+'.value==='+JSON.stringify(project)+' && '+ui(picker+' .path-picker-list[aria-busy=false]')+')'),'local presentation ready to add');
    await evaluate(entry+'.click()');
    await hit('accept the selected presentation',picker+' .path-picker-accept:not(:disabled)');
    try {await until(async()=>!(await evaluate('Boolean('+ui(picker)+')')) && (await labels()).includes(name),'select source '+name)}
    catch(error){throw new Error(error.message+' '+await evaluate(ui(picker)+'?.innerText.slice(-350)'))}
  }
  const sources=host.runtime.tree.startById('mokrew.documents');
  const entryFor=name=>sources.store.read().documents.find(entry=>entry.path===join(project,name));
  const original=entryFor(extras[2]);
  await pick(extras[2]);
  assert.equal((await labels()).length,5);
  assert.ok(sources.engines.has(original.id));
  const temporary='additional-source.pptx';
  copyFileSync(join(project,extras[2]),join(project,temporary));
  await pick(temporary);
  const borrowed=entryFor(temporary);
  assert.ok(borrowed && sources.engines.has(borrowed.id));
  await pick(temporary);
  assert.equal((await labels()).length,6);
  await press('移除 '+temporary);
  await until(()=>!sources.engines.has(borrowed.id),'removed deck released after duplicate selection');
  assert.ok(sources.engines.has(original.id));
  const retained={file:extras[2],removed:temporary,releaseAfterDuplicate:true};
  await press('仅当前文档');
  assert.deepEqual(await checked(),[photos]);
  await set('拆分方式','equal');
  await set('文档个数',3);
  assert.equal(await get('开始处理','disabled'),true);
  await set('文档个数',2);
  assert.equal(await get('开始处理','disabled'),false);
  await set('拆分方式','ranges');
  assert.equal(await evaluate(ui(ctl('每份页数'))+'.parentElement.hidden'),true);
  await set('页码范围 '+photos,'1–2;2');
  assert.equal(await get('开始处理','disabled'),true);
  await set('页码范围 '+photos,'1；2');
  assert.equal(await get('开始处理','disabled'),false);
  await set('拆分方式','fixed');
  await set('页码范围 '+photos,'1–2');
  await set('每份页数',1);
  const folder=await evaluate(ui(dialog+' small.muted')+'.textContent');
  await press('输出设置');
  await set('输出目录',join(project,'must-not-be-created'));
  await hit('cancel output settings','.pptx-assembly-settings[open] [aria-label="取消"]');
  assert.equal(await evaluate(ui(dialog+' small.muted')+'.textContent'),folder);
  await shot('pptx-assembly-split');
  await process(2);
  for(const [i,slide] of references[photos].entries()){
    const name=photos.replace('.pptx','-0'+(i+1)+'.pptx');
    checkFile(name,[slide],[['Review',1]]);
  }
  for(const other of [operations,...extras])assert.equal(existsSync(join(project,other.replace('.pptx','-01.pptx'))),false);
  const changeOutput=async (folder,reveal)=>{
    const path=join(project,folder);
    mkdirSync(path,{recursive:true});
    await press('输出设置');
    await set('输出目录',path);
    await set('超时停止（秒）',45);
    if(reveal)await press('完成后打开输出目录');
    await press('保存设置');
    return path;
  };
  const equal=await changeOutput('equal',false);
  await press('清空选择');
  await press(operations);
  await set('拆分方式','equal');
  await set('文档个数',5);
  await process(5);
  for(const [i,r] of [[0,[0,3]],[1,[3,6]],[2,[6,8]],[3,[8,10]],[4,[10,12]]]){
    checkFile(operations.replace('.pptx','-0'+(i+1)+'.pptx'),references[operations].slice(...r),[['Review',r[1]-r[0]]],equal);
  }
  const ranges=await changeOutput('ranges',true);
  await set('拆分方式','ranges');
  await set('页码范围 '+operations,'1；4-5');
  await process(2);
  await until(()=>evaluate(address+'?.value==='+JSON.stringify(ranges)),'open the selected output directory');
  await hit('leave the output folder',picker+' .path-picker-action[aria-label="取消"]');
  checkFile(operations.replace('.pptx','-01.pptx'),references[operations].slice(0,1),[['Review',1]],ranges);
  checkFile(operations.replace('.pptx','-02.pptx'),references[operations].slice(3,5),[['Review',2]],ranges);
  await pick(temporary);
  assert.ok(sources.engines.has(borrowed.id));
  await hit('close split output',dialog+' header button');
  await until(()=>!sources.engines.has(borrowed.id),'closing the assembly window returns the source');
  assert.ok(sources.engines.has(original.id));
  retained.releaseOnClose=true;
  await start('合并演示文稿');
  await press('仅当前文档');
  await press(operations);
  assert.deepEqual(await checked(),[operations,photos]);
  await press('下移 '+operations);
  await press('上移 '+photos);
  await press('上移 '+photos);
  await press('上移 '+photos);
  await press('上移 '+photos);
  assert.deepEqual(await checked(),[photos,operations]);
  await set('输出名称','merged.ppt');
  assert.equal(await get('开始处理','disabled'),true);
  await set('输出名称','part.pptx');
  await set('页码范围 '+operations,'3–4');
  await set('页码范围 '+photos,'2');
  await process(1);
  checkFile('part.pptx',[references[photos][1],...references[operations].slice(2,4)],[['Review',1],['Review (2)',2]]);
  await press('下移 '+photos);
  await press('下移 '+photos);
  assert.deepEqual(await checked(),[operations,photos]);
  await set('页码范围 '+operations,'1-12');
  await set('页码范围 '+photos,'1-2');
  await set('输出名称','merged.pptx');
  assert.ok(await evaluate(ui(dialog+' div.muted')+'.textContent.startsWith("14 页")'));
  await shot('pptx-assembly-merge');
  await process(1);
  checkFile('merged.pptx',[...references[operations],...references[photos]],[['Review',12],['Review (2)',2]]);
  await press('开始处理');
  await until(()=>evaluate(ui(dialog+' output')+'.textContent.includes("已完成 0")'),'existing path is not overwritten');
  assert.equal(sha(readFileSync(join(project,'merged.pptx'))),records.at(-1).sha256);
  for(const name of [operations,photos])assert.equal(sha(readFileSync(join(project,name))),inputHashes[name]);
  assert.equal((await status()).revision,revision);
  writeFileSync(join(output,'presentation-assembly.json'),JSON.stringify({inputHashes,records,retained},null,2)+'\n');
  passed('PPTX-U-S07 S08 S09 S10 S11 S12 current AST split and merge');
}
