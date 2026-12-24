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
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

const pdf='pdf-50-text-style-input.pdf';
export const pdfTextStyleFixtures=[['pdf-50-canal-native-links-bookmarks-and-text.pdf',pdf]];
const canvas='.pdf-stage[data-page="1"] canvas.pdf-page';
const original='UPPER RED TIDE LOWER';
const title='A. Portrait crop witness';
const ribbon='.document-ribbon:not([hidden])';
const field=(tag,caption)=>`.form-popover ${tag}[aria-label=${JSON.stringify(caption)}]`;

export async function checkPdfTextStyleDesktop(context) {
  const {activeDocument,evaluate,hit,host,openOffice,passed,project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,
    shot,ui,until,valueOf,waitForForm}=context;
  const actual=join(project,pdf);
  const before=readFileSync(actual);
  const native=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content;
  const runOf=async text=>(await native()).pages[0].textItems.find(run=>run.text===text);
  const select=async (source,range)=>{
    const initial=source.indexOf(range), end=initial+range.length;
    const text='.pdf-stage[data-page="1"] [data-office-pdf-text]';
    await until(()=>evaluate(`Boolean([...document.querySelectorAll(${JSON.stringify(text)})].find(run=>run.textContent===${JSON.stringify(source)}))`),
      'mount the source text run '+source);
    await evaluate(`(() => {
      const span=[...document.querySelectorAll(${JSON.stringify(text)})].find(run=>run.textContent===${JSON.stringify(source)});
      const range=document.createRange(); range.setStart(span.firstChild,${initial}); range.setEnd(span.firstChild,${end});
      getSelection().removeAllRanges(); getSelection().addRange(range);
      const rect=range.getBoundingClientRect();
      span.dispatchEvent(new PointerEvent('pointerup',{bubbles:true,button:0,clientX:rect.left+2,clientY:rect.top+rect.height/2}));
    })()`);
  };
  const format=async values=>{
    await hit('open formatting for the selected native characters',ribbon+' button[aria-label="所选文字格式"]:not(:disabled)');
    for (const [tag,caption,value] of values) await valueOf(field(tag,caption),value);
    await evaluate(`${ui('.form-popover form')}.requestSubmit()`);
    await waitForForm();
  };
  const textTable=async()=>(await native()).pages[0].textItems;
  const redPixels = () => evaluate(`(() => {
    const image=${ui(canvas)};
    if(!image?.width) return 0;
    const p=image.getContext('2d').getImageData(Math.round(image.width*.035),Math.round(image.height*.36),
      Math.round(image.width*.72),Math.round(image.height*.23)).data;
    let red=0;
    for(let i=0;i<p.length;i+=4) if(p[i]>160 && p[i+1]<155 && p[i+2]<163 && p[i]-p[i+1]>57 && p[i+3]>170) red++;
    return red;
  })()`);
  await resize(1560,970);
  await openOffice(pdf,canvas);
  const normalPixels=await redPixels();
  const starting=await runOf(original);
  const heading=await runOf(title);
  await hit('enter native PDF editing','button.document-mode[aria-label="编辑"]');
  await hit('open the editing ribbon',ribbon+' [role=tab][aria-label="编辑"]');
  await select(original,'RED TIDE');
  await format([['select','字体','Times'],['input','字号（pt）','12'],['input','字色（#RRGGBB）','#c6293b'],['select','粗体','true'],
    ['select','斜体','true'],['select','添加下划线','true'],['select','添加删除线','true'],['select','基线','super'],
    ['input','字符距（pt）','.23'],['input','文字不透明度（%）','65']]);
  const styled=await until(()=>runOf('RED TIDE'),'read the separately formatted native text operand');
  const tail=await runOf(' LOWER');
  assert.equal(styled.fontSize,12);
  assert.ok(styled.y>starting.y+4 && Math.abs(tail.y-starting.y)<1e-6);
  assert.ok(await runOf('UPPER '));
  assert.ok(tail.x>styled.x+styled.width-.5);
  await until(async()=>await redPixels()>normalPixels+25,'paint the edited red native glyphs and decorations in the real canvas');
  await shot('checklist-pdf-native-typography-range');
  await select(title,'Portrait');
  await format([['select','基线','sub']]);
  const lower=await until(()=>runOf('Portrait'),'author a separate native subscript run');
  assert.ok(lower.y<heading.y-3);
  assert.equal(lower.fontSize,heading.fontSize);
  await saveDocument();
  assert.deepEqual(readFileSync(actual).subarray(0,before.length),before);
  await reopenSavedOffice(pdf,canvas);
  const reopened=await native();
  const operations=reopened.pages[0].renderOps;
  assert.ok(reopened.pages[0].textItems.some(item=>item.text==='RED TIDE' && item.fontSize===12));
  assert.ok(reopened.pages[0].textItems.some(item=>item.text==='Portrait' && item.y<heading.y-3));
  assert.ok((await textTable()).some(item=>item.text===' LOWER' && item.y===starting.y));
  assert.ok(operations.some(op=>op.type==='setGraphicsAlpha' && Math.abs(op.fillAlpha-.65)<1e-8));
  assert.ok(operations.filter(op=>op.type==='stroke').length>=2);
  const actualBytes=readFileSync(actual).subarray(before.length).toString('latin1');
  for (const operator of ['/BaseFont /Times-BoldItalic','0.23 Tc','4.32 Ts','-3.84 Ts','/ca 0.65','/CA 0.65']) assert.ok(actualBytes.includes(operator),operator);
  await until(async()=>await redPixels()>normalPixels+25,'paint the selected formatting again after native reopen');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(actual,join(savedChecklistSamples,'pdf-50-native-styled-text-reopened.pdf'));
  }
  await shot('checklist-pdf-native-typography-reopened');
  passed('PDF-E058','PDF-E059','PDF-E060','PDF-E061','PDF-E062','PDF-E063','PDF-E064','PDF-E065','PDF-E066','PDF-E067','PDF-E071');
}
