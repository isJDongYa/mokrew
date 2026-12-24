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

const source='pdf-09-page-organization.pdf';
export const pdfCoreAlignmentFixtures=[source];
export async function checkPdfCoreAlignmentDesktop({openOffice,activeDocument,host,evaluate,resize,hit,ui,until,shot,project,savedChecklistSamples}){
  await resize(1460,948);
  const reference=join(project,'pdf-k207-middle-insert.pdf');
  const left=join(project,source);
  const bytes=readFileSync(left);
  copyFileSync(left,reference);
  await openOffice(source,'canvas.pdf-page');
  const main=await activeDocument();
  const send=(action,args)=>host.runtime.dispatch(action,args);
  const {id}=await send('document.open',{path:reference,editor:true});
  await send('document.mode',{id,edit:true});
  const status=id=>send('document.status',{id});
  const modify=async edit=>send('document.pdfEdit',{id,revision:(await status(id)).revision,edit});
  await modify({operation:'insertBlankPage',position:3,width:390,height:610});
  for(const direction of ['undo','redo'])await send('document.command',{id,direction});
  await send('document.save',{id});
  await send('document.discard',{id});
  const revised=readFileSync(reference);
  assert.ok(revised.subarray(0,bytes.length).equals(bytes));
  const before=await status(main);
  const dialog='.pdf-compare-dialog[open]';
  const button=title=>' button[aria-label='+JSON.stringify(title)+']:enabled';
  const state=()=>evaluate(`(()=>{const dialog=${ui(dialog)};
    if(!dialog||dialog.querySelector('.pdf-compare-content').ariaBusy!=='false')return;
    return {pages:[...dialog.querySelectorAll('.pdf-compare-sheet')].map(n=>Number(n.dataset.page)),
      status:dialog.querySelector('.pdf-compare-status').textContent};
  })()`);
  const result=[];
  const check=async(a,b,phrase)=>{
    const match=await until(async()=>{
      const row=await state();
      return row?.pages.join(',')===[a,b].join(',')&&row.status.includes(phrase)&&row;
    },'render comparison '+a+' to '+b+' '+phrase);
    result.push(match);
  };
  await hit('choose a second real file from the workspace','.document-reading-controls:not([hidden])'+button('比对 PDF'));
  const picker='.path-picker[open]';
  await hit('open the saved revision with an inserted page',picker+' .path-picker-row[data-path='+JSON.stringify(reference)+']');
  await hit('confirm the reference file',picker+button('确认'));
  await check(1,1,'变化像素');
  const compare=caption=>hit(caption,dialog+button(caption));
  await compare('自动对齐');await check(1,1,'本页相同');
  await compare('下一组页面');await check(2,2,'本页相同');
  await compare('下一组页面');await check(0,3,'插入');
  await shot('k207-inserted-page');
  await compare('下一组页面');await check(3,4,'本页相同');
  await shot('k207-matched-after-insertion');
  await compare('上一组页面');await check(0,3,'插入');
  await compare('自动对齐');await check(0,3,'变化像素');
  await compare('关闭比对');
  assert.equal((await status(main)).revision,before.revision);
  assert.deepEqual(readFileSync(left),bytes);
  assert.deepEqual(readFileSync(reference),revised);
  const dest=savedChecklistSamples??project;
  writeFileSync(join(dest,'pairs.json'),JSON.stringify(result,null,2));
  copyFileSync(reference,join(dest,'09-aligned-reference.pdf'));
  console.log('Measured PDF-K-207',JSON.stringify(result));
}

export async function checkPdfRevisionChanges(ctx){
  const {openOffice,activeDocument,host,evaluate,resize,hit,ui,until,shot,project,savedChecklistSamples}=ctx;
  await resize(1460,948);
  const reference=join(project,'pdf-same-book-edited.pdf');
  const left=join(project,source);
  const bytes=readFileSync(left);
  copyFileSync(left,reference);
  await openOffice(source,'canvas.pdf-page');
  const main=await activeDocument(),send=(action,args)=>host.runtime.dispatch(action,args);
  const {id}=await send('document.open',{path:reference,editor:true});
  await send('document.mode',{id,edit:true});
  const status=id=>send('document.status',{id});
  const target=async(page,name)=>{
    const data=(await send('document.preview',{id,page,textHitGeometry:true})).content;
    return data.pages[0].textItems.find(r=>r.text===name).editTarget;
  };
  const edit=async change=>{
    const before=await status(id);
    await send('document.pdfEdit',{id,revision:before.revision,edit:change});
    for(const direction of ['undo','redo']){
      await send('document.command',{id,direction});
      assert.equal((await status(id)).cursor,before.cursor+(direction==='redo'?1:0));
    }
  };
  await edit({operation:'replaceText',pageNumber:1,target:await target(1,'Foreword'),text:'Preface'});
  await edit({operation:'setTextBlockGeometry',pageNumber:2,target:await target(2,'Deck control'),dx:12,dy:-9});
  await send('document.save',{id});await send('document.discard',{id});
  const revised=readFileSync(reference);
  assert.deepEqual(revised.subarray(0,bytes.length),bytes);
  const before=await status(main);
  const dialog='.pdf-compare-dialog[open]';
  const button=title=>' button[aria-label='+JSON.stringify(title)+']:enabled';
  await hit('open a revised copy with text and position differences','.document-reading-controls:not([hidden])'+button('比对 PDF'));
  const picker='.path-picker[open]';
  await hit('open the saved revision',picker+' .path-picker-row[data-path='+JSON.stringify(reference)+']');
  await hit('confirm the reference file',picker+button('确认'));
  await hit('align both native revisions',dialog+button('自动对齐'));
  const state=()=>evaluate(`(()=>{
    const dialog=${ui(dialog)};
    if(!dialog || dialog.querySelector('.pdf-compare-content').ariaBusy!=='false')return;
    return {pages:[...dialog.querySelectorAll('.pdf-compare-sheet')].map(n=>Number(n.dataset.page)),
      status:dialog.querySelector('.pdf-compare-status').innerText,changes:dialog.querySelector('.pdf-compare-changes').innerText,
      marks:[...dialog.querySelectorAll('.pdf-compare-sheet')].map(n=>[...n.querySelectorAll('.pdf-compare-mark')].map(m=>m.title))};
  })()`);
  const current=await until(async()=>{const r=await state();return r?.status.includes('文字变化')&&r},'identify changed heading');
  console.log('heading comparison',current);
  await hit('focus changed heading on both pages',dialog+' .pdf-compare-change[data-change="0"]');
  const focused=await state();
  assert.deepEqual(focused.pages,[1,1]);
  assert.match(focused.marks[0].join(' '),/Foreword/u);
  assert.match(focused.marks[1].join(' '),/Preface/u);
  await shot('pdf-compare-both-runs');
  await hit('step to layout only',dialog+button('下一组页面'));
  const layout=await until(async()=>{const r=await state();return r?.pages.join() ==='2,2'&&r},'pair two unchanged headings');
  console.log('position comparison',layout);
  assert.match(layout.status,/图形或版式变化/u);
  assert.ok(!layout.status.includes('文字变化'));
  assert.match(layout.changes,/未发现文字变更/u);
  await shot('pdf-compare-layout-only');
  await hit('close without modifying either file',dialog+button('关闭比对'));
  assert.equal((await status(main)).revision,before.revision);
  assert.deepEqual(readFileSync(left),bytes);
  assert.deepEqual(readFileSync(reference),revised);
  writeFileSync(join(savedChecklistSamples,'revisions.json'),JSON.stringify({focused,layout},null,2));
  copyFileSync(reference,join(savedChecklistSamples,'pdf-same-book-edited.pdf'));
}
