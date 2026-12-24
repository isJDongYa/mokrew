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
import {join} from 'node:path';
import {readFileSync,writeFileSync} from 'node:fs';
import {createHash} from 'node:crypto';
import {getDocument} from 'pdfjs-dist/legacy/build/pdf.mjs';
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {assertTestCopy} from './check-docx-t021-desktop.mjs';

export const parityFiles=['docx-31-yard-switchgear-booklet.docx','docx-10-section-columns-and-breaks.docx'];
const preview='.word-print-preview[open]';
const control=key=>preview+' [data-word-print-'+key+']';
const paper='.document-body .office-page[data-document-page]';
const digest=data=>createHash('sha256').update(data).digest('hex');

function downloads(){
  const blobs=new Map(),original=URL.createObjectURL,click=HTMLAnchorElement.prototype.click;
  URL.createObjectURL=function(blob){
    const url=original.call(this,blob);
    if(blob.type==='application/pdf')blobs.set(url,blob);
    return url;
  };
  HTMLAnchorElement.prototype.click=function(){
    const blob=blobs.get(this.href);
    if(!this.download||!blob)return click.call(this);
    blobs.delete(this.href);
    const reader=new FileReader();
    reader.onload=()=>{window.parityPDF=String(reader.result).split(',',2)[1]};
    reader.readAsDataURL(blob);
  };
}

function sheets(){
  return Array.from(document.querySelectorAll('.word-print-sheets .word-print-sheet > .word-print-paper'),p=>({
    face:p.dataset.wordPrintFace??'',
    pages:p.dataset.wordPrintOutputSide?[...p.querySelectorAll(':scope > [data-word-print-source]')].map(j=>Number(j.dataset.wordPrintSource)||null):[Number(p.dataset.wordPrintPage)],
    label:p.dataset.wordPrintLabel,
    text:p.textContent,
  }));
}

async function print(ctx,scenario,report,expected){
  const {evaluate,until,hit,savedChecklistSamples,shot}=ctx;
  const button=control('export-pdf')+':enabled';
  const observed=await until(async()=>{
    const actual=await evaluate('('+sheets.toString()+')()');
    if(JSON.stringify(actual.map(p=>p.pages))!==JSON.stringify(expected))return;
    if(await evaluate('Boolean(document.querySelector('+JSON.stringify(button)+'))'))return actual;
  },scenario+' expected print sides');
  await shot(scenario);
  const options=await evaluate(`Object.fromEntries(['range','scope','layout','duplex'].map(k=>[k,document.querySelector('.word-print-preview[open] [data-word-print-'+k+']')?.value]))`);
  await evaluate('window.parityPDF=null');
  await hit('export actual '+scenario,button);
  const output=await until(()=>evaluate('window.parityPDF'),scenario+' downloaded',90000);
  const data=Buffer.from(output,'base64');
  writeFileSync(join(savedChecklistSamples,scenario+'.pdf'),data);
  const job=getDocument({data:new Uint8Array(data),verbosity:0,isEvalSupported:false});
  const items=[];
  try {
    const pdf=await job.promise;
    assert.equal(pdf.numPages,observed.length);
    for(let n=1;n<=pdf.numPages;n++){
      const page=await pdf.getPage(n);
      const text=(await page.getTextContent()).items.filter(t=>t.str).map(t=>({s:t.str,x:t.transform[4],y:t.transform[5]}));
      items.push({page:n,size:page.view,text});
    }
  } finally {await job.destroy()}
  report[scenario]={observed,options,items,hash:digest(data)};
  return report[scenario];
}

export async function checkParitySheets(ctx){
  const {openOffice,evaluate,hit,click,valueOf,tree,passed,toggleMax,resize}=ctx;
  const d=localDocxDriver(ctx);
  const build=readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim();
  await evaluate('('+downloads.toString()+')()');
  for(const [i,name]of parityFiles.entries()){
    if(i)await toggleMax(false);
    const t=probe(ctx,name),copy=assertTestCopy(ctx.project,name);
    await resize(1556,966);
    await openOffice(name,paper+'[data-document-page="6"]');
    const body=()=>evaluate(`[...document.querySelectorAll('${paper}')].map(page=>({
      page:Number(page.dataset.documentPage),label:page.dataset.pageLabel,blank:page.hasAttribute('data-blank-section-page'),
      header:page.querySelector(':scope > header')?.textContent,footer:page.querySelector(':scope > footer')?.textContent,
      text:page.textContent,
    }))`);
    const live=await body(),before=await d.status(),record={name,source:copy.hash,build,live};
    const save=()=>t.report(i?'blank-stories':'booklet-order',record);
    save();
    const agent=await t.pages(i?'blank-paper':'numbered-paper');
    assert.equal(agent.length,live.length);
    assert.deepEqual(agent.map(p=>p.physical),live.map(s=>s.page));
    await hit('open print sheets','.document-reading-controls [aria-label="打印预览"]');
    if(i===0){
      const labels=['vii','viii','ix','31','32','33'];
      assert.deepEqual(live.map(s=>s.label),labels);
      await valueOf(control('layout'),'booklet');
      const booklet=await print(ctx,'booklet',record,[[null,1],[2,null],[6,3],[4,5]]);
      save();
      assert.equal(booklet.options.duplex,'shortEdge');
      assert.deepEqual(booklet.observed.map(s=>s.face),['front','back','front','back']);
      await valueOf(control('layout'),'single');
      await valueOf(control('scope'),'section');
      await evaluate(`(()=>{const n=document.querySelector('[data-word-print-range]');n.value='1:vii,2:31';n.dispatchEvent(new Event('input',{bubbles:true}))})()`);
      const subset=await print(ctx,'subset',record,[[1],[4]]);
      save();
      const panels=['CEDAR','SPRUCE','POPLAR','WILLOW','BIRCH','MAPLE'];
      for(const batch of [booklet,subset])for(const [index,s]of batch.items.entries()){
        const found=s.text.sort((a,b)=>a.x-b.x).map(t=>t.s.trim()).filter(t=>t.startsWith('PANEL '));
        const expected=batch.observed[index].pages.filter(Boolean).map(p=>'PANEL '+panels[p-1]);
        assert.deepEqual(found,expected);
      }
    }else{
      const blank=live.filter(s=>s.blank);
      assert.deepEqual(blank.map(s=>s.page),[2,5]);
      assert.ok(blank.every(p=>!p.header&&!p.footer&&!p.text.trim()));
      const variants=['FIELD NOTES · FIRST PAGE','FIELD NOTES · ODD PAGE','FIELD NOTES · EVEN PAGE'];
      assert.deepEqual([1,3,4].map(n=>live[n-1].header),variants);
      const result=await print(ctx,'parity',record,live.map(s=>[s.page]));
      save();
      for(const n of [2,5])assert.deepEqual(result.items[n-1].text,[]);
      for(const n of [1,3,4])assert.ok(result.items[n-1].text.map(i=>i.s).join('').includes(live[n-1].header));
    }
    await click(preview+' button[aria-label="关闭"]');
    const after=await d.status();
    for(const k of ['revision','cursor','dirty'])assert.equal(after[k],before[k]);
    record.after=await body();
    assert.deepEqual(record.after,live);
    record.disk=copy.check();
    assert.equal(record.disk,record.source);
    save();
  }
  passed('DOCX-07-OUT-04');
}

export { downloads as collectWordPrint, print as checkPrintedSheets };
