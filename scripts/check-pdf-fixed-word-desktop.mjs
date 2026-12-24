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
import {copyFileSync,existsSync,readFileSync} from 'node:fs';
import {join} from 'node:path';
import {owner,page} from './check-pdf-core-metrics-desktop.mjs';

export const fixedWordFixtures=['pdf-51-harbor-tag-table-controls.pdf','pdf-20-scanned-registration-and-ocr.pdf'];
export async function fixedWord(ctx) {
  const {activeDocument,call,evaluate,hit,host,openOffice,project,savedChecklistSamples,shot,toggleMax,ui,until,valueOf,waitForForm,workspace}=ctx;
  const modal='.pdf-docx-conversion[open] ';
  for(const [index,file] of fixedWordFixtures.entries()){
    const source=readFileSync(join(project,file));
    const sizes=index?[[612,792],[725,945]]:[[420,300]];
    await owner(ctx);
    await openOffice(file,page(1));
    const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
    if((await status()).mode!=='edit')await hit('open PDF tools','button.document-mode[aria-label="编辑"]');
    await until(async()=>(await status()).mode==='edit','PDF editor');
    await hit('convert PDF','[role=tab][aria-label="转换"]');
    await hit('select Word','button[aria-label="预览文字转 Word"]');
    await valueOf('.form-popover input[aria-label="转换页码范围"]',index?'1-2':'1');
    await valueOf('.form-popover select[aria-label="版面模式"]','fixed');
    await hit('create fixed-size Word pages','.form-popover button[type=submit]');
    await waitForForm();
    await until(()=>evaluate('Boolean('+ui(modal+'.office-page')+')'),'reopened Word preview');
    await hit('inspect rasterization notices',modal+'summary');
    const report=await evaluate(ui(modal+'.pdf-conversion-details')+'.textContent');
    assert.ok(report.includes('整页图片不可直接改字')&&report.includes('图片 '+sizes.length),report);
    for(let i=1;i<=sizes.length;i++)assert.ok(report.includes('整页图片 · '+i+' · 固定版面'),report);
    await until(()=>evaluate("[...document.querySelectorAll('"+modal+"img')].filter(i=>i.naturalWidth>0).length==="+sizes.length),'visible original page images');
    console.log(file,report);
    await shot('fixed-preview-'+index);
    const name=file.replace('.pdf','.docx'),path=join(project,name);
    await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:project});
    try{
      await hit('download Word copy',modal+'button[aria-label="下载 DOCX"]');
      await until(()=>existsSync(path),'Word download');
    }finally{await call('Page.setDownloadBehavior',{behavior:'default'})}
    if(savedChecklistSamples)copyFileSync(path,join(savedChecklistSamples,name));
    await hit('close preview',modal+'button[aria-label="关闭"]');
    await toggleMax(false);
    await valueOf('select[aria-label="文件工作区"]',workspace.id);
    await owner(ctx);
    const papers='.document-pages[data-word-pages] .office-page';
    await openOffice(name,papers);
    const {word}= (await host.runtime.dispatch('document.preview',{id:await activeDocument()})).content;
    const pictures=word.blocks.filter(b=>b.type==='image');
    assert.deepEqual(word.sections.map(({pageLayout:s})=>[s.width,s.height]),sizes);
    assert.deepEqual(pictures.map(p=>[p.width,p.height]),sizes);
    const geometry=()=>evaluate(`[...document.querySelectorAll('${papers}')].map(p=>{
      const b=p.getBoundingClientRect(),i=p.querySelector('img[data-word-page-image]'),r=i?.getBoundingClientRect();
      return [b.width,b.height,i?.naturalWidth,r?.left-b.left,r?.top-b.top,r?.width,r?.height];
    })`);
    await until(async()=>(await geometry()).filter(row=>row[2]>0).length===sizes.length,'pages reopened from disk');
    const actual=await geometry();
    console.log('fixed page bounds and picture offsets',JSON.stringify(actual));
    assert.equal(actual.length,sizes.length);
    for(const [i,[width,height,,x,y,w,h]] of actual.entries()){
      assert.ok(Math.abs(width/height-sizes[i][0]/sizes[i][1])<.01);
      assert.ok([x,y,width-w,height-h].every(n=>Math.abs(n)<=2));
    }
    await shot('fixed-reopened-'+index);
    assert.deepEqual(readFileSync(join(project,file)),source);
    await toggleMax(false);
  }
}
