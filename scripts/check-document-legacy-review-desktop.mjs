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
// Run under a current host assembled with the original provider packages.
// Only the test build is assembled. Do not replace an installed provider.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {copyFileSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
export const docxLegacyFixtures=['docx-01-operations-handbook.docx'];
export const xlsxLegacyFixtures=['xlsx-02-sparse-grid-last-cell.xlsx'];
export const pptxLegacyFixtures=['arch07-P417-8c10f25f.pptx'];
export async function checkLegacyReception(ctx) {
  const {host,tree,resize,openOffice,reopenSavedOffice,activeDocument,hit,until,evaluate,shot,project,savedChecklistSamples,saveDocument}=ctx;
  const [format,name,surface]=[
    ['docx',docxLegacyFixtures[0],'.document-body .office-page[data-document-page="1"]'],
    ['xlsx',xlsxLegacyFixtures[0],'.worksheet-grid:not([hidden])'],
    ['pptx',pptxLegacyFixtures[0],'.slide-surface[data-document-page="1"]:not([hidden])'],
  ].find(([f])=>process.env['MOKREW_'+f.toUpperCase()+'_SCENARIO']==='legacyReception');
  const path=join(project,name);
  const digest=()=>createHash('sha256').update(readFileSync(path)).digest('hex');
  const trace={format,name,build:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),steps:[]};
  function record(step,details) {
    trace.steps.push({step,digest:digest(),details});
    writeFileSync(join(savedChecklistSamples,'legacy.json'),JSON.stringify(trace,null,2));
    console.log(format,step);
  }
  await resize(1620,970);
  await openOffice(name,surface);
  let id=await activeDocument();
  const call=(action,options={})=>host.runtime.dispatch('document.'+action,{id,...options});
  const status=()=>call('status');
  const workspace=ctx.workspace?.id ?? (await status()).workspaceId;
  const invoke=async(name,input)=>{
    let result=await host.runtime.dispatch('tool.invoke',{workspace,name,input});
    if (result.detailResource) result=JSON.parse(host.runtime.resources.bytes(result.detailResource).toString('utf8'));
    if (!result.ok) throw new Error(result.text);
    return result.value ?? JSON.parse(result.text);
  };
  const read=selector=>invoke('document_read',{id,[format==='docx'?'word':format]:selector});
  const provider=host.runtime.tree.startById('mokrew.document.'+format);
  const original=digest();
  await hit('edit the original sample','button.document-mode[aria-label="编辑"]');
  await until(async()=> (await status()).mode==='edit','edit mode');
  record('opened',await status());
  const origin=await status();
  const readValue=async changed=>{
    if(format==='docx') {
      const expected=changed?'NB-019':'NB-001';
      const found=(await read({scope:'search',query:expected})).content.word.items;
      const cell=found.find(row=>row.cellId && row.tableId);
      assert.ok(cell,JSON.stringify(found));
      const paragraph=(await read({scope:'paragraph',id:cell.paragraphId})).content.word;
      assert.equal(paragraph.text.slice(cell.startOffset,cell.endOffset),expected);
      const control=(await read({scope:'search',query:'NB-002'})).content.word.items;
      assert.ok(control.some(row=>row.tableId===cell.tableId && row.cellId!==cell.cellId));
      return {cell,paragraph,command:{kind:'word.editTextSelection',paragraphId:cell.paragraphId,
        startOffset:cell.startOffset,endOffset:cell.endOffset,text:'NB-019'}};
    }
    if(format==='xlsx') {
      const sheet=(await read({scope:'overview'})).content.xlsx.items[0].id;
      const get=async cell=>(await read({scope:'cell',sheetId:sheet,cell})).content.xlsx.cell;
      const edge=await get('XFD1048576');
      const cell=await get('AA24000');
      assert.equal(edge.value,'SPARSE END / XFD1048576');
      if (changed) {assert.equal(cell.formula.text,'40+2');assert.equal(cell.value,42)}
      else assert.equal(cell.value,'SPARSE MIDDLE / AA24000');
      return {cell,edge,command:{kind:'sheet.setCell',sheet,cell:'AA24000',value:null,formula:{kind:'normal',text:'40+2'}}};
    }
    const slide=(await read({scope:'slide',page:1})).content.pptx;
    const shape=slide.shapes.items.find(item=>item.name==='Native marker');
    assert.equal(shape.text,changed?'ALPHA 4172':'ALPHA 417');
    return {shape,command:{kind:'presentation.replaceText',slideId:slide.slide.slideId,search:'ALPHA 417',replacement:'ALPHA 4172'}};
  };
  const before=await readValue(false);
  record('before',before);
  const target={product:'unmeasured',version:'1',platform:'macos',language:'zh-CN',fonts:'device',purpose:'display'};
  const review={stage:format==='xlsx'?'calculate':format==='pptx'?'display':'save',targets:[target]};
  for(const [label,operation] of [['desktop',()=>call('preview',{view:'document-compatibility',review})],
      ['agent',()=>invoke('document_read',{id,review})]]) {
    await assert.rejects(operation(),error=>{
      record(label+'-unsupported',{code:error.code,message:error.message});
      return /不支持.*兼容检查|DOCUMENT_REVIEW_UNAVAILABLE/u.test(error.message);
    });
  }
  assert.equal((await status()).revision,origin.revision);
  const request={id,revision:origin.revision,command:before.command,requestId:'legacy-07'};
  const first=await invoke('document_edit',request);
  const after=await status();
  assert.equal(after.cursor,origin.cursor+1);
  assert.equal(digest(),original);
  const retry=await invoke('document_edit',request);
  assert.equal((await status()).revision,after.revision);
  record('replay',{request,first,retry,after,content:await readValue(true)});
  for(const direction of ['undo','redo']) {
    await call('command',{revision:(await status()).revision,direction});
    record(direction,{status:await status(),content:await readValue(direction==='redo')});
  }
  await until(()=>evaluate('!!document.querySelector(".office-quick-actions button[aria-label=保存]:not(:disabled)")'),'updated save control');
  if(format==='pptx') {
    await hit('open slideshow ribbon','.document-ribbon:not([hidden]) [role=tab][aria-label=放映]');
    await hit('play the edited heading','.document-ribbon:not([hidden]) button[aria-label=从当前页放映]');
    const stage='.office-slideshow[open] .office-slideshow-stage';
    await until(()=>evaluate('document.querySelector("'+stage+'")?.textContent.includes("ALPHA 4172")'),'edited heading in presentation');
    await shot('legacy-playing');
    record('playing',{title:'ALPHA 4172'});
    await hit('close slideshow','.office-slideshow[open] button[aria-label=关闭]');
  }
  const hasAdapter=!!provider.driver?.compatibility;
  assert.equal(hasAdapter,false);
  assert.equal(digest(),original);
  await saveDocument();
  assert.equal((await status()).dirty,false);
  assert.notEqual(digest(),original);
  const previous=id;
  await reopenSavedOffice(name,surface);
  id=await activeDocument();
  assert.notEqual(id,previous);
  record('reopened',{hasAdapter,source:await status(),content:await readValue(true)});
  await shot('legacy-reopened');
  copyFileSync(path,join(savedChecklistSamples,name));
}
