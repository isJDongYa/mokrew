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
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {owner,tool,page,stage,action} from './check-pdf-core-metrics-desktop.mjs';

const file='pdf-59-canal-print-range-and-paper.pdf';
export const organizedFixtures=[file];
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
export async function checkOrganizedCopy(ctx){
  const {project,tree,savedChecklistSamples:out,resize,call,openOffice,activeDocument,host,hit,
    until,shot,ui,evaluate,saveDocument,reopenSavedOffice,valueOf,waitForForm}=ctx;
  const source=join(project,file),original=readFileSync(source),folder=join(project,'selected-pages');
  mkdirSync(folder,{recursive:true});
  const report={file,build:hash(readFileSync(join(tree,'tree-lock.json'))),source:hash(original),steps:[]};
  const record=(name,values)=>{
    report.steps.push({name,...values});
    writeFileSync(join(out,'extraction.json'),JSON.stringify(report,null,2)+'\n');
    console.log('Selection',name);
  };
  await resize(1590,1000);
  await owner(ctx);
  await openOffice(file,page(1));
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const read=async scope=>(await tool(ctx,'document_read',{id:await activeDocument(),pdf:{scope}})).content;
  const editor=async()=>{
    if((await status()).mode!=='edit')await hit('enable editing','button.document-mode[aria-label="编辑"]');
    await until(async()=>(await status()).mode==='edit','live PDF editing');
  };
  const state=async()=>{
    const {id,revision,cursor,historyNode,dirty}=await status();
    const {documentId,pages,revision:astRevision}=await read('overview');
    const fields=(await read('fields')).items.map(f=>[f.name,f.widgets.map(w=>w.pageNumber)]);
    const outline=(await read('outline')).items.map(o=>[o.title,o.pageNumber]);
    const annotations=(await read('annotations')).items.map(e=>[e.annotation.subtype,e.page,e.annotation.ref]);
    return {id,revision,cursor,historyNode,dirty,documentId,astRevision,pages,fields,outline,annotations,disk:hash(readFileSync(source))};
  };
  const displayed=async()=>{
    const {content}=await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1});
    await until(()=>evaluate(ui(stage(1)+' .pdf-surface')+'?.dataset.pdfRevision==='+JSON.stringify(String(content.astRevision.revision))),'show selected revision');
  };
  const history=async(label,cursor)=>{
    await displayed();
    await hit('history '+label,'.office-quick-actions '+action(label)+':enabled');
    await until(async()=>(await status()).cursor===cursor,label+' reaches AST');
    await displayed();
  };
  await editor();
  const commands=[
    {operation:'addOutlineItem',title:'Last sheet',pageNumber:3,parentOutlineId:null},
    {operation:'addNamedDestination',name:'detail',pageNumber:3,fit:'XYZ',parameters:[45,270,1]},
    {operation:'addLinkAnnotation',pageNumber:1,x:35,y:87,width:72,height:22,target:{kind:'page',pageNumber:3}},
    {operation:'addFormField',pageNumber:3,fieldType:'text',name:'Kept',x:85,y:60,width:100,height:23},
    {operation:'addFormField',pageNumber:2,fieldType:'text',name:'Removed',x:89,y:75,width:96,height:23},
  ];
  for(const [i,edit] of commands.entries()){
    const id=await activeDocument(),{revision}=await status();
    await host.runtime.dispatch('document.pdfEdit',{id,revision,edit});
    const after=await state();
    assert.equal(after.cursor,i+1);
    assert.equal(after.disk,report.source);
    record('create-'+i,after);
  }
  await history('撤销',4);
  assert.deepEqual((await state()).fields,[['Kept',[3]]]);
  await history('重做',5);
  const before=await state();
  record('before-selection',before);
  assert.deepEqual(before.pages.map(p=>p.label),['SHEET-7','SHEET-8','SHEET-9']);
  assert.deepEqual(before.fields,[['Kept',[3]],['Removed',[2]]]);
  assert.deepEqual(before.outline,[['Last sheet',3]]);
  const provider=host.runtime.tree.startById('mokrew.document.pdf');
  const root=provider.get(await activeDocument()).native.ast();
  const active=await activeDocument();
  await assert.rejects(host.runtime.dispatch('document.preview',{id:active,view:'page-copy',pageNumbers:[1,2]}),
    /引用|referenced/u);
  assert.deepEqual(await state(),before);
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:folder});
  await hit('organize pages','.pdf-organize-tools '+action('组织页面'));
  await hit('extract actual selection','.pdf-organize-tools '+action('抽取选中页'));
  await valueOf('.form-popover input[aria-label="抽取页码范围"]','1,3');
  await shot('extract-targets');
  await evaluate(ui('.form-popover form')+'.requestSubmit()');
  await waitForForm();
  const name=file.replace('.pdf','-pages.pdf'),result=join(folder,name);
  await until(()=>existsSync(result),'actual two-page download');
  const bytes=readFileSync(result);
  writeFileSync(join(out,'selection.pdf'),bytes);
  assert.equal(provider.get(active).native.ast(),root);
  assert.deepEqual(await state(),before);
  record('after-selection',{...await state(),output:hash(bytes),sameRoot:true});
  await saveDocument();
  writeFileSync(join(out,'prepared.pdf'),readFileSync(source));
  await reopenSavedOffice(file,page(1));
  const cold=await state();
  record('reopened-source',cold);
  assert.equal(cold.dirty,false);
  assert.deepEqual(cold.fields,before.fields);
  assert.deepEqual(cold.outline,before.outline);
  await ctx.toggleMax(false);
  await evaluate(ui('.file-list')+'.dispatchEvent(new KeyboardEvent("keydown",{key:"F10",shiftKey:true,bubbles:true}))');
  await hit('refresh local files','[role=menuitem][aria-label="刷新"]');
  await hit('open exports','.file-row[aria-label="selected-pages"]');
  await openOffice(name,page(1));
  const copy=await state();
  record('reopened-copy',copy);
  assert.deepEqual(copy.pages.map(p=>p.label),['SHEET-7','SHEET-9']);
  assert.deepEqual(copy.fields,[['Kept',[2]]]);
  assert.deepEqual(copy.outline,[['Last sheet',2]]);
  assert.notEqual(copy.documentId,cold.documentId);
  assert.equal(copy.cursor,0);
  await shot('reopened-selection');
}
