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
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createCanvas } from '@napi-rs/canvas';
import { getDocument } from 'pdfjs-dist/legacy/build/pdf.mjs';
import { collectDownloads } from './check-docx-theme-print-desktop.mjs';

export const pdfFixtures=[
  'docx-04-multilingual-formatting.docx','docx-51-heading-contents.docx',
  'docx-33-reservoir-flow-equations.docx','docx-24-gantry-clearance-anchors.docx',
];

const clean=s=>s.normalize('NFKC').replace(/[\s\u200b-\u200f\u202a-\u202e]/gu,'');
function printedPage(){
  return [...document.querySelectorAll('.word-print-sheets .word-print-paper')].map(page=>{
    const area=page.getBoundingClientRect();
    const box=node=>{
      const r=node.getBoundingClientRect();
      return [(r.left-area.left)/area.width,(r.top-area.top)/area.height,r.width/area.width,r.height/area.height];
    };
    return {
      lines:[...page.querySelectorAll('p[data-paragraph]')].map(p=>p.innerText),
      links:[...page.querySelectorAll('a[data-word-bookmark-ref]')].map(a=>{
        const id=a.getAttribute('href')?.slice(1);
        const dest=id&&document.getElementById(id);
        return {name:a.dataset.wordBookmarkRef,id,page:dest?.closest('[data-word-print-page]')?.dataset.wordPrintPage};
      }),
      equations:[...page.querySelectorAll('math,[data-word-equation-ordinal]')].filter(n=>!n.parentElement.closest('[data-word-equation-ordinal]')).map(box),
      pictures:[...page.querySelectorAll('img')].map(box)
    };
  });
}
async function probe(bytes,preview,save){
  const task=getDocument({data:new Uint8Array(bytes),verbosity:0,isEvalSupported:false});
  const results=[];
  try {
    const pdf=await task.promise;
    assert.equal(pdf.numPages,preview.length);
    for(let n=1;n<=pdf.numPages;n++){
      const page=await pdf.getPage(n);
      const viewport=page.getViewport({scale:2});
      const canvas=createCanvas(viewport.width,viewport.height);
      const ctx=canvas.getContext('2d');
      await page.render({canvas,canvasContext:ctx,viewport}).promise;
      const text=(await page.getTextContent()).items.map(v=>v.str??'').join('');
      const destinations=[];
      for(const a of await page.getAnnotations()){
        const dest=typeof a.dest==='string'?await pdf.getDestination(a.dest):a.dest;
        if(dest)destinations.push(await pdf.getPageIndex(dest[0])+1);
      }
      const ink=([x,y,w,h])=>{
        const pixels=ctx.getImageData(Math.floor(x*canvas.width),Math.floor(y*canvas.height),
          Math.max(1,Math.round(w*canvas.width)),Math.max(1,Math.round(h*canvas.height))).data;
        let count=0;
        for(let i=0;i<pixels.length;i+=4)if(pixels[i+3]>0&&Math.min(pixels[i],pixels[i+1],pixels[i+2])<205)count++;
        return count;
      };
      const p=preview[n-1],match=p.lines.filter(line=>clean(line).length>=4&&clean(text).includes(clean(line)));
      results.push({text,matched:match.length,destinations,equations:p.equations.map(ink),pictures:p.pictures.map(ink)});
      save('page-'+n+'.png',canvas.toBuffer('image/png'));
      page.cleanup();
    }
  } finally {await task.destroy()}
  return results;
}
export async function exportPdfCases(context,fixtures,prefix,beforeExport){
  const {evaluate,openOffice,mouseClick,until,resize,savedChecklistSamples:out}=context;
  const preview='dialog.word-print-preview[open]',button=preview+' [data-word-print-export-pdf]:enabled';
  const action='.document-ribbon:not([hidden]) button[aria-label="导出 PDF"]';
  const visible=selector=>evaluate('Boolean(document.querySelector('+JSON.stringify(selector)+')?.getClientRects().length)');
  await resize(1620,980);
  const reports=[];
  for(const file of fixtures){
    const tag=file.slice(5,7),save=(name,data)=>{if(out)writeFileSync(join(out,prefix+tag+'-'+name),data)};
    await openOffice(file,'.office-page');
    const edit='button.document-mode[aria-label="编辑"]';
    if(await visible(edit))await mouseClick(edit);
    await beforeExport?.(file,save);
    await until(()=>visible(action),'PDF export button for '+file);
    await evaluate('('+collectDownloads.toString()+')()');
    try{
      await evaluate('window.docxThemePdf=null');
      await mouseClick(action);
      await until(()=>visible(button),'PDF preview '+file);
      await context.shot(prefix+tag+'-pdf-preview');
      const paper=await evaluate('('+printedPage.toString()+')()');
      await mouseClick(button);
      await until(()=>evaluate('typeof window.docxThemePdf==="string"'),'PDF download '+file);
      const bytes=Buffer.from(await evaluate('window.docxThemePdf'),'base64');
      save('output.pdf',bytes);
      const pages=await probe(bytes,paper,save);
      save('report.json',JSON.stringify({file,paper,pages},null,2));
      reports.push({file,tag,paper,pages});
      await mouseClick(preview+' button[aria-label="关闭"]');
      await until(async()=>!await visible(preview),'close preview');
    }finally{await evaluate('window.docxFinishTheme()')}
    await context.toggleMax(false);
  }
  return reports;
}
export async function checkSearchablePdf(context){
  const reports=await exportPdfCases(context,pdfFixtures,'k227-');
  for(const {file,tag,paper,pages} of reports){
    for(const page of pages)assert.ok(page.matched>=1,file+' text');
    if(tag==='04')assert.match(clean(pages[0].text),/普通文字Normal/u);
    if(tag==='51'){
      const links=paper.flatMap(p=>p.links);
      assert.ok(links.length>=2);
      assert.ok(links.every(l=>Number(l.page)>0));
      for(const dest of links)assert.ok(pages.some(p=>p.destinations.includes(Number(dest.page))),JSON.stringify(dest));
    }
    if(tag==='33'||tag==='24'){
      const objects=pages.flatMap(p=>tag==='33'?p.equations:p.pictures);
      assert.ok(objects.length>=(tag==='33'?7:5)&&objects.every(n=>n>0),file+' '+objects);
    }
  }
  context.passed('DOCX-K-227');
}
