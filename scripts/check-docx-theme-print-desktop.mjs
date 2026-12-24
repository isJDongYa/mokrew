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
// Real workbench export, including the Electron print service. Limit download
// interception to this test window and restore both browser methods on exit.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createCanvas } from '@napi-rs/canvas';
import { getDocument } from 'pdfjs-dist/legacy/build/pdf.mjs';
import { chooseWorkbenchTheme, paperPictureFixtures } from './check-docx-visual-desktop.mjs';

export { paperPictureFixtures };
const digest=bytes=>createHash('sha256').update(bytes).digest('hex');

export async function renderedPages(bytes) {
  const task=getDocument({data:new Uint8Array(bytes),verbosity:0,isEvalSupported:false});
  const result=[];
  try {
    const pdf=await task.promise;
    for(let i=1;i<=pdf.numPages;i++) {
      const page=await pdf.getPage(i);
      const viewport=page.getViewport({scale:2});
      const canvas=createCanvas(viewport.width,viewport.height);
      const canvasContext=canvas.getContext('2d');
      await page.render({canvas,canvasContext,viewport}).promise;
      const text=(await page.getTextContent()).items.map(v=>v.str??'').join('');
      const image=canvasContext.getImageData(0,0,canvas.width,canvas.height);
      result.push({size:[canvas.width,canvas.height],text:digest(text),raster:digest(image.data)});
      page.cleanup();
    }
  } finally {
    await task.destroy();
  }
  return result;
}

export function collectDownloads() {
  const original=URL.createObjectURL, click=HTMLAnchorElement.prototype.click;
  const blobs=new Map();
  URL.createObjectURL=function(blob){
    const url=original.call(this,blob);
    if(blob.type==='application/pdf')blobs.set(url,blob);
    return url;
  };
  HTMLAnchorElement.prototype.click=function(){
    const blob=blobs.get(this.href);
    if(!blob || !this.download)return click.call(this);
    blobs.delete(this.href);
    const reader=new FileReader();
    reader.onload=()=>{ window.docxThemePdf=String(reader.result).split(',')[1] };
    reader.readAsDataURL(blob);
  };
  window.docxFinishTheme=()=>{
    URL.createObjectURL=original;
    HTMLAnchorElement.prototype.click=click;
    delete window.docxThemePdf;
    delete window.docxFinishTheme;
    return true;
  };
  return true;
}

export async function checkDocxThemePrint(context) {
  const {evaluate,call,openOffice,mouseClick,until,resize,shot,passed,savedChecklistSamples:out}=context;
  const [file]=paperPictureFixtures;
  const write=(name,data)=>{if(out)writeFileSync(join(out,name),data)};
  const picture='.document-body .office-page [data-word-picture="1"]';
  const preview='dialog.word-print-preview[open]';
  const action='.document-ribbon:not([hidden]) button[aria-label="导出 PDF"]';
  const button=preview+' [data-word-print-export-pdf]:enabled';
  const visible=selector=>evaluate('Boolean(document.querySelector('+JSON.stringify(selector)+')?.getClientRects().length)');
  const report={file};
  async function measure(theme) {
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:35,y:35});
    await evaluate('document.querySelector(".document-body").scrollTop=0');
    await until(()=>visible(action),'PDF export button');
    await evaluate(`(()=>{
      const title=document.querySelector('.document-body .office-page p[data-paragraph]');
      const selection=getSelection();
      const range=new Range();
      range.selectNodeContents(title);
      selection.removeAllRanges();
      selection.addRange(range);
      return true;
    })()`);
    await until(()=>evaluate('getSelection().toString().includes("Valve Marker")'),'select the title');
    await shot('docx-k223-'+theme);
    const box=await evaluate(`(()=>{
      const node=document.querySelector(${JSON.stringify(picture)});
      const paper=node.closest('.office-page');
      const image=node.querySelector('img');
      const view=document.querySelector('.document-body').getBoundingClientRect(),p=paper.getBoundingClientRect();
      const x=Math.ceil(Math.max(p.left,view.left))+4, y=Math.ceil(Math.max(p.top,view.top))+4;
      const rect=n=>{const r=n.getBoundingClientRect();return [r.x-p.x,r.y-p.y,r.width,r.height]};
      const guide=paper.querySelector('[data-word-grid-edges]');
      const grid=guide && getComputedStyle(guide,'::after');
      return {grid:grid && [grid.borderColor,grid.borderStyle],theme:document.documentElement.dataset.theme,selected:node.hasAttribute('data-selected'),
        image:[image.naturalWidth,image.naturalHeight],geometry:[...paper.querySelectorAll('[data-paragraph],td,img')].map(rect),
        clip:{x,y,width:Math.floor(Math.min(p.right,view.right))-x-4,height:Math.floor(Math.min(p.bottom,view.bottom))-y-4,scale:1}};
    })()`);
    assert.equal(box.theme,theme);
    assert.equal(box.selected,false);
    assert.ok(box.image[0]>0 && box.geometry.length>2);
    const capture=async()=>Buffer.from((await call('Page.captureScreenshot',{format:'png',clip:box.clip})).data,'base64');
    const selected=await capture();
    await evaluate(`(()=>{
      const style=document.createElement('style');
      style.id='docx-k223-hide-overlays';
      style.textContent='.word-paragraph-overlay{visibility:hidden!important} .document-body *{caret-color:transparent!important} .document-body ::selection{background-color:transparent!important} .document-body ::highlight(word-paper-inactive){background-color:transparent!important}';
      // Gridlines are editing overlays like selections. Keep real cell
      // borders visible and compare the guide colors separately.
      style.textContent += ' .document-body [data-word-grid-edges]::after{content:none!important}';
      document.head.append(style);
      return true;
    })()`);
    try {
      const png=await capture();
      write(theme+'-paper.png',png);
      write(theme+'-selection.png',selected);
      assert.notEqual(digest(selected),digest(png));
      return {...box,digest:digest(png),selection:digest(selected)};
    } finally {
      await evaluate("document.getElementById('docx-k223-hide-overlays').remove()");
    }
  }
  async function exportPdf(label) {
    await evaluate('window.docxThemePdf=null');
    await mouseClick(action);
    await until(()=>visible(button),'print sheet ready');
    const previewPages=await evaluate(`[...document.querySelectorAll('.word-print-sheets .word-print-paper')].map(page=>({
      handles:page.querySelectorAll('[data-word-resize],.word-picture-handles,.word-picture-resize,[data-selected]').length,
      guides:page.querySelectorAll('[data-word-grid-edges],[data-word-borderless]').length,
      images:page.querySelectorAll('img').length,text:page.textContent.length
    }))`);
    assert.ok(previewPages.length && previewPages.some(p=>p.images>0 && p.text>0),JSON.stringify(previewPages));
    assert.ok(previewPages.every(p=>p.handles===0 && p.guides===0),JSON.stringify(previewPages));
    await mouseClick(button);
    await until(()=>evaluate('typeof window.docxThemePdf==="string"'),'receive PDF download');
    const bytes=Buffer.from(await evaluate('window.docxThemePdf'),'base64');
    assert.equal(bytes.subarray(0,5).toString(),'%PDF-');
    write(label+'.pdf',bytes);
    await mouseClick(preview+' button[aria-label="关闭"]');
    await until(async()=>!await visible(preview),'close preview');
    const pages=await renderedPages(bytes);
    assert.equal(pages.length,previewPages.length);
    return {previewPages,pages};
  }
  await resize(1620,980);
  await openOffice(file,'.office-page');
  const edit='button.document-mode[aria-label="编辑"]';
  if(await visible(edit))await mouseClick(edit);
  await until(()=>visible(picture),'picture');
  await evaluate('('+collectDownloads.toString()+')()');
  try {
    report.dark=await measure('dark');
    report.plain=await exportPdf('dark-unselected');
    await chooseWorkbenchTheme(context,'light');
    report.light=await measure('light');
    await mouseClick(picture);
    await until(()=>visible(picture+'[data-selected] .word-picture-handles'),'picture selection and grips');
    await shot('docx-k223-export-with-handles');
    report.selected=await exportPdf('light-selected');
    assert.deepEqual(report.dark.geometry,report.light.geometry);
    assert.deepEqual(report.dark.clip,report.light.clip);
    assert.notEqual(report.dark.selection,report.light.selection);
    assert.notEqual(report.dark.grid[0],report.light.grid[0]);
    assert.ok([report.dark, report.light].every(({grid})=>grid[1].includes('dashed')));
    assert.equal(report.dark.digest,report.light.digest);
    assert.deepEqual(report.plain,report.selected);
  } finally {
    await evaluate('window.docxFinishTheme()');
    write('theme-print.json',JSON.stringify(report,null,2)+'\n');
  }
  passed('DOCX-K-223');
}
