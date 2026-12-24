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
import {action,editReady} from './check-pdf-core-metrics-desktop.mjs';
import {key} from './check-pdf-local-desktop.mjs';

const file='pdf-09-page-organization.pdf';
export const pageFixtures=[file];
export const order=ctx=>exercise(ctx,'order');
export const blank=ctx=>exercise(ctx,'blank');
export const size=ctx=>exercise(ctx,'size');
export const stitch=ctx=>exercise(ctx,'stitch');
export const split=ctx=>exercise(ctx,'split');
async function exercise(ctx,kind){
  const {activeDocument,host,project,hit,ui,evaluate,valueOf,shot,until,saveDocument,reopenSavedOffice,savedChecklistSamples:out}=ctx;
  const path=join(project,file),original=readFileSync(path);
  const selected=['blank','split'].includes(kind)?2:1;
  await editReady(ctx,file,selected);
  const send=async(method,params={})=>host.runtime.dispatch('document.'+method,{id:await activeDocument(),...params});
  const get=async page=>(await send('preview',{view:'workbench',page})).content;
  const state=async()=>{
    const doc=await get(1);
    const sheets=[];
    for(let n=1;n<=doc.pageCount;n++){
      const p=(n===1?doc:await get(n)).pages[0];
      sheets.push({media:p.mediaBox,crop:p.cropBox,rotation:p.rotation,width:p.width,height:p.height,
        text:p.textItems.map(t=>t.text),links:(p.annotations??[]).filter(t=>t.subtype==='Link').map(t=>[t.rect,t.destination.pageNumber])});
    }
    return {sheets,labels:doc.pageLabels.map(p=>p.label),outline:doc.outline[0].pageNumber};
  };
  const start=await state(),before=await send('status');
  const command=name=>hit(name,'.document-ribbon '+action(name));
  const field=label=>'.form-popover [aria-label="'+label+'"]';
  const summary='.form-popover .pdf-range-summary';
  const submit=async()=>{
    await shot('pdf-'+kind+'-preview');
    await hit('apply page settings','.form-popover button[type=submit]:enabled');
  };
  await hit('page tab','.document-ribbon [role=tab][aria-label="页面"]');
  if(kind==='order'){
    await command('多列组织页面');
    const range='[data-pdf-grid] input[aria-label="选择物理页码"]';
    await until(()=>evaluate('!!'+ui(range)),'show the grid range');
    await valueOf(range,'2-4');
    await evaluate(ui(range)+'.focus();'+ui(range)+'.select()');
    await key(ctx,'Delete',46);
    assert.equal(await evaluate(ui(range)+'.value'),'');
    assert.equal(await evaluate('!!'+ui('.pdf-delete-pages-summary')),false);
    await valueOf(range,'2-4');
    const target='[data-pdf-grid] [data-office-pdf-page="2"]';
    await evaluate(ui(target)+'.focus()');
    await key(ctx,'Delete',46);
    await until(()=>evaluate('!!'+ui('.pdf-delete-pages-summary')),'confirm deletion only in the grid');
    await shot('pdf-delete-range-dialog');
    await key(ctx,'Escape',27);
    await until(()=>evaluate('!'+ui('.pdf-delete-pages-summary')),'cancel deletion');
    assert.deepEqual(await send('status'),before);
    await valueOf(range,'2-4');
    await hit('reverse only the selected pages','[data-pdf-grid] '+action('选中页逆序')+':enabled');
    const notice=await until(()=>evaluate(ui('.pdf-delete-pages-summary')+'?.innerText'),'see scope before confirm');
    assert.match(notice,/2 · ii、3 · DIVIDER、4 · CAL-8 → 4 · CAL-8、3 · DIVIDER、2 · ii/);
    assert.match(notice,/4 → 2/);
    await shot('pdf-reverse-range-preview');
    await hit('commit range reversal','[role=menuitem][aria-label="确认逆序"]');
  }else if(kind==='blank'){
    const dialog='.pdf-page-import-preview[open] ';
    await command('插入空白页');
    const confirm=dialog+action('确认页面变更')+':enabled';
    await until(()=>evaluate('!!'+ui(confirm)),'preview empty sheet insertion');
    assert.match(await evaluate(ui(dialog.trim())+'.innerText'),/原页 2 · ii 之后/);
    await hit('cancel page change',dialog+action('取消'));
    await until(()=>evaluate('!'+ui(dialog.trim())),'dismiss the preview');
    assert.deepEqual(await send('status'),before);
    await command('插入空白页');
    await until(()=>evaluate('!!'+ui(confirm)),'review page three');
    await shot('pdf-blank-preview');
    await hit('accept inserted page',confirm);
  }else if(kind==='size'){
    await command('统一纸张尺寸');
    await valueOf(field('纸张页码范围'),'2-4');
    await valueOf(field('纸张宽度（pt）'),'720');
    await valueOf(field('纸张高度（pt）'),'960');
    assert.match(await evaluate(ui(summary)+'.innerText'),/缩放与平移内容/);
    await submit();
  }else if(kind==='split'){
    await command('分割当前页面');
    await valueOf(field('列数'),'1');
    await valueOf(field('行数'),'2');
    assert.match(await evaluate(ui(summary)+'.innerText'),/按顺序生成 2 页/);
    await submit();
  }else{
    await command('拼接页面');
    await valueOf(field('拼接页码范围'),'1-3');
    await valueOf(field('拼接方向'),'grid');
    await valueOf(field('拼接列数'),'4');
    assert.equal(await evaluate(ui('.form-popover button[type=submit]')+'.disabled'),true);
    await valueOf(field('拼接列数'),'2');
    const notice=await evaluate(ui(summary)+'.innerText');
    assert.match(notice,/1 · i、2 · ii、3 · DIVIDER.*1152 × 1584.*2 × 2/);
    assert.match(notice,/链接.*阻止/);
    await submit();
  }
  const wait=async n=>until(async()=> (await send('status')).cursor===n,'history '+n+' for '+kind);
  await wait(1);
  const applied=await state(),s=applied.sheets;
  if(kind==='order'){
    assert.deepEqual(applied.labels,['i','CAL-8','DIVIDER','ii','CAL-9','CAL-10']);
    assert.equal(applied.outline,2);
    assert.equal(s[3].links[0][1],2);
    for(const i of [0,4,5])assert.deepEqual(s[i],start.sheets[i]);
  }else if(kind==='blank'){
    assert.equal(s.length,7);assert.deepEqual(s[2].text,[]);
    assert.deepEqual(s[3].text,start.sheets[2].text);
    await until(()=>evaluate(ui('.pdf-page-status')+'?.textContent.startsWith("3 / 7")'),'newly inserted page active');
  }else if(kind==='size'){
    const sizes=(await get(1)).pageSizes;
    for(const i of [1,2,3]){
      const {mediaBox:[x,y,right,top],rotation,userUnit}=sizes[i];
      const dims=[(right-x)*userUnit,(top-y)*userUnit];
      assert.deepEqual(rotation%180?dims.reverse():dims,[720,960]);
      assert.deepEqual(s[i].text,start.sheets[i].text);
      assert.equal(rotation,start.sheets[i].rotation);
    }
    for(const i of [0,4,5])assert.deepEqual(s[i],start.sheets[i]);
  }else if(kind==='split'){
    assert.equal(s.length,7);
    assert.deepEqual(s[1].crop,[0,360,540,720]);
    assert.deepEqual(s[2].crop,[0,0,540,360]);
  }else{
    assert.equal(s.length,4);
    assert.deepEqual(s[0].media,[0,0,1152,1584]);
    assert.equal(s[0].links[0][1],2);
    assert.match(s[0].text.join(' '),/Foreword/);
    assert.ok(s[0].text.includes('Deck control')&&s[0].text.includes('Divider'));
  }
  await shot('pdf-'+kind+'-applied');
  for(const direction of ['undo','redo']){
    await send('command',{direction});
    await wait(direction==='undo'?0:1);
    assert.deepEqual(await state(),direction==='undo'?start:applied);
  }
  assert.deepEqual(readFileSync(path),original);
  await saveDocument();
  await reopenSavedOffice(file,'canvas.pdf-page');
  assert.deepEqual(await state(),applied);
  await shot('pdf-'+kind+'-reopened');
  writeFileSync(join(out,'page-plan.json'),JSON.stringify({kind,start,applied},null,2));
  copyFileSync(path,join(out,'page-'+kind+'.pdf'));
}
