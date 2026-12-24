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
import {execFileSync} from 'node:child_process';
import {editReady,action} from './check-pdf-core-metrics-desktop.mjs';
import {historyStep} from './check-pdf-local-desktop.mjs';
import {inventory,includeSources,chooseSources,dialog,insertPrepared} from './check-pdf-source-pages-desktop.mjs';

const E='pdf-09-page-organization.pdf';
const word='docx-72-inspection-appendix.docx',sheet='xlsx-03-print-ranges-and-breaks.xlsx',slides='pptx-04-classic-aspect-ratio.pptx';
const inputs=[word,sheet,slides];
const broken='docx-103-truncated-package-directory.docx';
export const officeSourceFixtures=[E];
const outputs=inputs.map(f=>f.replace(/\.[^.]+$/u,'.pdf'));
async function start(ctx){
  const checks=includeSources(ctx,[...inputs,broken].map(name=>'__echoink_document_fixtures__/'+name.split('.').at(-1)+'/'+name));
  const original=readFileSync(join(ctx.project,E));
  await editReady(ctx,E,2);
  return {verify:()=>checks.forEach(check=>check()),original};
}
async function prepared(ctx,withFailure=false) {
  const {until,ui,evaluate,shot}=ctx;
  const read=()=>evaluate(`[...document.querySelectorAll('.pdf-page-sources li')].map(n=>({name:n.querySelector('strong').textContent,report:n.querySelector('.muted').textContent}))`);
  await until(async()=>(await read()).every(e=>!e.report.includes('正在读取')),'complete all source projections',100000);
  const rows=await read();
  console.log('source projections',rows);
  await shot('pdf-office-projection-list');
  assert.match(await evaluate(ui(dialog.trim())+'.innerText'),/按打印版式生成静态图片页/u);
  for(const item of rows){
    if(withFailure&&item.name===broken)assert.ok(item.report&&!/^[1-9]\d* 页/u.test(item.report),item.report);
    else assert.match(item.report,/^[1-9]\d* 页/u,item.name+' '+item.report);
  }
  return rows;
}
export async function checkOfficeBatch(ctx){
  const {hit,until,project,evaluate,ui,call,shot,toggleMax,openOffice,host,activeDocument,savedChecklistSamples:dir}=ctx;
  const {verify,original}=await start(ctx);
  await chooseSources(ctx,[...inputs,broken],true);
  const rows=await prepared(ctx,true);
  assert.deepEqual(rows.map(e=>e.name),[...inputs,broken]);
  assert.match(rows[0].report,/^2 页/u);assert.match(rows[1].report,/Print, Q4/u);assert.match(rows[2].report,/^3 页/u);
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:project});
  await hit('download separate files',dialog+action('下载生成的 PDF')+':enabled');
  await until(()=>outputs.every(name=>existsSync(join(project,name))),'write three valid PDF documents',20000);
  await call('Page.setDownloadBehavior',{behavior:'default'});
  assert.equal(existsSync(join(project,broken.replace('.docx','.pdf'))),false);
  assert.equal(await evaluate(ui(dialog+'[role=status]')+'.textContent'),'已请求下载 3 / 4');
  await shot('pdf-office-saved-list');
  await hit('return to the target',dialog+action('关闭'));
  verify();assert.deepEqual(readFileSync(join(project,E)),original);
  await toggleMax(false);
  await evaluate(ui('.file-list')+'.dispatchEvent(new KeyboardEvent("keydown",{key:"F10",shiftKey:true,bubbles:true}))');
  await hit('refresh file tree','[role=menuitem][aria-label="刷新"]');
  for(const [index,name] of outputs.entries()){
    if(index)await toggleMax(false);
    await openOffice(name,'canvas.pdf-page');
    const pdf=(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content;
    assert.equal(pdf.pageCount,parseInt(rows[index].report));
    assert.ok(pdf.pages[0].images.length);
    console.log('reopened',name,pdf.pageCount,pdf.pages[0].mediaBox);
    await shot('pdf-reopened-office-'+index);
    copyFileSync(join(project,name),join(dir,name));
  }
  console.log(execFileSync(process.env.MOKREW_PDF_PYTHON,['-c',`
import pymupdf,sys
for i,file in enumerate(sys.argv[1:]):
 with pymupdf.open(file) as doc:
  for p in doc:
   pix=p.get_pixmap()
   print(i,p.number,p.rect,pix.color_count())
   assert pix.color_count()>10
   if i==0:assert abs(p.rect.width-612)<1 and abs(p.rect.height-792)<1
   if i==1:assert p.rect.width>p.rect.height
   if i==2:assert p.rect.width==768 and p.rect.height==576
`,...outputs.map(f=>join(project,f))],{encoding:'utf8'}));
}

export async function checkOfficeInsert(ctx){
  const {until,project,host,activeDocument,shot,valueOf,ui,evaluate,saveDocument,reopenSavedOffice,savedChecklistSamples:dir}=ctx;
  const {original,verify}=await start(ctx);
  const get=async(page=1)=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page})).content;
  const confirm=async n=>{
    const result=await get();
    assert.equal(result.pageCount,n);
    assert.deepEqual(result.outline.map(x=>[x.title,x.pageNumber]),[['Calibration bookmark',n-2]]);
    console.log('original outlines after page changes',n,result.outline.map(x=>x.pageNumber));
  };
  const rows=[{name:word,after:2,count:2},{name:sheet,after:4,count:6},{name:slides,after:10,count:2}];
  await confirm(6);
  const geometry=async entry=>{
    for(let n=entry.after+1;n<=entry.after+entry.count;n++){
      const page=(await get(n)).pages[0];
      assert.equal(page.images.length,1);
      const [, ,w,h]=page.mediaBox;
      if(entry.name===word)assert.ok(Math.abs(w-612)<.01&&Math.abs(h-792)<.01);
      if(entry.name===sheet)assert.ok(Math.abs(w-842)<1&&Math.abs(h-595)<1);
      if(entry.name===slides)assert.deepEqual([w,h],[768,576]);
    }
  };
  for(const [step,entry] of rows.entries()){
    const before=await inventory(ctx);
    await chooseSources(ctx,[entry.name]);
    const [row]=await prepared(ctx);
    if(entry.name===sheet) {
      assert.match(row.report,/^6 页.*R3C1–R17C4.*R18C5–R36C6.*R3C8–R17C12.*R18C8–R36C12/u);
      assert.equal(row.report.split('100%').length,7);
    }
    if(entry.name===slides)await valueOf(dialog+'input[aria-label="来源页码 · '+slides+'"]','3,1');
    await insertPrepared(ctx,entry.after,entry.count);
    await confirm(4+entry.after+entry.count);
    await geometry(entry);
    await historyStep(ctx,'撤销',step);
    await confirm(4+entry.after);
    assert.deepEqual(await inventory(ctx),before);
    await historyStep(ctx,'重做',step+1);
    await confirm(4+entry.after+entry.count);
    await until(()=>evaluate('!!'+ui('canvas.pdf-page')),'paper ready after redo');
  }
  verify();
  assert.deepEqual(readFileSync(join(project,E)),original);
  await saveDocument();await reopenSavedOffice(E,'canvas.pdf-page');
  await confirm(16);
  for(const row of rows)await geometry(row);
  await shot('pdf-reopened-office-pages');
  copyFileSync(join(project,E),join(dir,'organized.pdf'));
}
