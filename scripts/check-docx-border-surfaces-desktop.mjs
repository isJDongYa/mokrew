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
import {writeFileSync} from 'node:fs';
import {createCanvas} from '@napi-rs/canvas';
import {getDocument} from 'pdfjs-dist/legacy/build/pdf.mjs';
import {sha} from './docx-edition-inputs.mjs';
import {artFiles,surfaceCopy,inspectSurfaces} from './docx-border-surfaces.mjs';
import {setup} from './check-docx-region-transfer-desktop.mjs';
import {collectDownloads} from './check-docx-theme-print-desktop.mjs';

export const files=[artFiles[1]];
const screen='.document-body .office-page[data-document-page="1"]';
const preview='.word-print-preview[open] .word-print-sheets .word-print-paper';
const ribbon='.document-ribbon:not([hidden])';
const rgb=hex=>'rgb('+[...Buffer.from(hex,'hex')].join(', ')+')';

function inspect(root){
  const paper=document.querySelector(root);
  const p=paper&&Array.from(paper.querySelectorAll('p')).find(n=>n.textContent.includes('Review line'));
  const cell=paper?.querySelector('td'),frame=paper?.querySelector('.word-page-border');
  const top=p?.querySelector('[data-word-border-edge="top"]'),bottom=p?.querySelector('[data-word-border-edge="bottom"]');
  if(!p||!cell||!frame||!top||!bottom)return;
  const style=n=>getComputedStyle(n);
  const edge=n=>[style(n).borderTopColor,style(n).borderTopWidth,style(n).borderLeftWidth,style(n).borderRightWidth];
  return {paragraph:edge(top),cell:edge(cell),page:edge(frame),fill:[style(p).backgroundColor,style(cell).backgroundColor],
    automatic:[style(bottom).borderBottomColor===style(bottom).color,style(frame).borderBottomColor===style(frame).color],
    marks:[...p.querySelectorAll('[data-word-border-edge]')].map(n=>n.dataset.wordBorderEdge).sort()};
}
async function pdfInk(bytes,stroke,fill){
  const task=getDocument({data:new Uint8Array(bytes),verbosity:0,isEvalSupported:false});
  try{
    const pdf=await task.promise;
    assert.equal(pdf.numPages,3);
    const page=await pdf.getPage(1);
    const viewport=page.getViewport({scale:2}),canvas=createCanvas(viewport.width,viewport.height);
    const ctx=canvas.getContext('2d');
    await page.render({canvas,canvasContext:ctx,viewport}).promise;
    const {data}=ctx.getImageData(0,0,canvas.width,canvas.height);
    const tally=hex=>{
      const [r,g,b]=Buffer.from(hex,'hex');
      let total=0;
      for(let i=0;i<data.length;i+=4)if(Math.abs(data[i]-r)<=2&&Math.abs(data[i+1]-g)<=2&&Math.abs(data[i+2]-b)<=2)total++;
      return total;
    };
    const result={sha256:sha(bytes),pages:pdf.numPages,stroke:tally(stroke),fill:tally(fill),fallback:[tally('11EE00'),tally('00EEDD')]};
    assert.ok(result.stroke>1000&&result.fill>3000,JSON.stringify(result));
    assert.deepEqual(result.fallback,[0,0]);
    page.cleanup();
    return result;
  }finally{await task.destroy();}
}

export async function surfaces(c){
  const [name]=files,tag='surface-colors';
  const store=(file,data)=>{if(c.savedChecklistSamples)writeFileSync(join(c.savedChecklistSamples,file),data);};
  const d=await setup(c,name,tag,bytes=>{
    const prepared=surfaceCopy(name,bytes);
    store(tag+'-input.docx',prepared);return prepared;
  });
  const click=async selector=>{await d.observe(selector);await c.mouseClick(selector);};
  // HSL lightness at 128/255 tint and 64/255 shade. Forest contributes
  // accent1 266847 and accent2 B87C22, overriding the two direct RGB values.
  const initial=['7F7F7F','404040'],forest=['78CEA3','2E1F09'];
  async function view(stage,[stroke,fill],root=screen){
    const data=inspectSurfaces(await d.word(),stroke,fill);
    const visual=await c.until(async()=>{
      const state=await c.evaluate('('+inspect+')('+JSON.stringify(root)+')');
      return state?.page[0]===rgb(stroke)&&state;
    },stage+' rendered page theme');
    for(const edge of [visual.paragraph,visual.cell,visual.page])assert.deepEqual(edge,[rgb(stroke),'4px','0px','0px']);
    assert.deepEqual(visual.automatic,[true,true]);
    assert.deepEqual(visual.marks,['bottom','top']);
    assert.deepEqual(visual.fill,[rgb(fill),rgb(fill)]);
    await d.step(stage,{data,visual});
    await c.shot(tag+'-'+stage);
    return visual;
  }
  await d.clickGlyph(screen+' p[data-paragraph="'+d.original.blocks[0].id+'"]',2);
  await view('initial',initial);
  await click(ribbon+' [data-office-tab="design"]');
  await click(ribbon+' button[aria-label="文档主题"]:enabled');
  await click('.menu button[aria-label="山林"]:enabled');
  await d.count(1);await view('forest',forest);
  await d.back('撤销',0);await view('undo',initial);
  await d.back('重做',1);await view('redo',forest);
  await d.save(/^word\/theme\/theme1\.xml$/u);
  const saved=await view('saved',forest);
  await c.evaluate('('+collectDownloads+')()');
  try{
    await click('button.document-mode[aria-label="编辑"]');
    await d.observe(ribbon);
    await click('.office-file-menu');
    await click('[role=menuitem][aria-label="打印预览"]');
    await d.observe(preview);
    // Compare computed border widths at the same CSS zoom as the editor.
    await click('.word-print-preview[open] [data-word-print-zoom]+button');
    await c.until(()=>c.evaluate('document.querySelector(".word-print-preview[open] [data-word-print-zoom]").value==="100%"'),'print at 100%');
    const printed=await view('preview',forest,preview);
    assert.deepEqual(printed,saved);
    await click('dialog.word-print-preview[open] [data-word-print-export-pdf]:enabled');
    const bytes=Buffer.from(await c.until(()=>c.evaluate('window.docxThemePdf'),'PDF output'),'base64');
    store(tag+'.pdf',bytes);
    const result=await pdfInk(bytes,...forest);
    await d.step('PDF',result);
  }finally{await c.evaluate('window.docxFinishTheme()');}
  c.passed('WM-05');
}
