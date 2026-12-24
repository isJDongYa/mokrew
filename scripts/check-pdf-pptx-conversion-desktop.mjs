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
import {copyFileSync,existsSync,mkdirSync} from 'node:fs';
import {join} from 'node:path';
import {readFileSync} from 'node:fs';
import {tableDriver} from './check-pptx-table-menu-desktop.mjs';
import {replaceSlideTextInput,slideTextEditor} from './check-pptx-text-input.mjs';

const fixture='pdf-82-mixed-page-powerpoint-conversion.pdf';
const converted=fixture.replace(/\.pdf$/u,'.pptx');
export const pdfPptxConversionFixtures=[fixture];

export async function checkPdfPptxConversionDesktop(context,openTools) {
  const {openOffice,activeDocument,host,until,evaluate,ui,project,call,hit,valueOf,waitForForm,
  shot,toggleMax,resize,passed,savedChecklistSamples,workspace}=context;
  const original=readFileSync(join(project,fixture));
  const nativePdf='.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
  const ribbon='.document-ribbon:not([hidden]) ';
  const modal='.pdf-pptx-conversion[open]';
  const nativeSlide='.document-body .slide-surface[data-document-page="1"]:not([hidden])';
  const sample=page=>until(()=>evaluate(`(() => {
    const image=${ui(modal+' .pdf-pptx-conversion-paper > img[data-pdf-converted-source-page="'+page+'"]')};
    if (!image?.complete || image.naturalWidth===0) return false;
    const canvas=document.createElement('canvas');
    const {naturalWidth:width,naturalHeight:height}=image;
    canvas.width=width;
    canvas.height=height;
    const context=canvas.getContext('2d');
    context.drawImage(image,0,0);
    const color=Array.from(context.getImageData(Math.floor(width/2),Math.floor(height*(${page}===2?.59:.75)),1,1).data);
    return {color,top:parseFloat(image.style.insetBlockStart),height:parseFloat(image.style.blockSize)};
  })()`),'render the reopened native PowerPoint slide for PDF page '+page);
  await resize(1530,950);
  await openOffice(fixture,nativePdf);
  await until(()=>evaluate(`Boolean(${ui(nativePdf)}?.width)`),'mount the real PDF page canvas');
  await hit('switch the PDF to native editing','button.document-mode[aria-label="编辑"]');
  if(openTools)await openTools('预览转 PowerPoint');
  else {
    await hit('select the conversion ribbon',ribbon+'[role=tab][aria-label="转换"]');
    await hit('open editable-slide conversion settings',ribbon+'button[aria-label="预览转 PowerPoint"]');
  }
  await valueOf('.form-popover input[aria-label="转换页码范围"]','1-2');
  await hit('preview two converted PDF pages','.form-popover button[type=submit]');
  await waitForForm();
  const first=await sample(1);
  assert.deepEqual(first,{color:[36,122,176,255],top:0,height:100});
  await shot('pdf-82-native-powerpoint-conversion-portrait');
  await hit('preview the next generated slide',modal+' button[aria-label="下一张幻灯片"]');
  const second=await sample(2);
  assert.deepEqual(second.color,[184,61,92,255]);
  assert.equal(second.top,0);
  assert.equal(second.height,100);
  assert.match(await evaluate(ui(modal+' [role=status]')+'.textContent'),/可编辑文本框 1 个/);
  await shot('pdf-82-native-powerpoint-conversion-landscape');
  const saved=join(project,converted);
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:project});
  await hit('download the already previewed PowerPoint file',modal+' button[aria-label="下载 PPTX"]');
  await until(()=>existsSync(saved),'save the converted PowerPoint document');
  await call('Page.setDownloadBehavior',{behavior:'default'});
  await hit('close conversion preview',modal+' button[aria-label="关闭"]');
  await toggleMax(false);
  await valueOf('select[aria-label="文件工作区"]',workspace.id);
  const {commit,finish,wait}=await tableDriver(context,'pdfPptxConversion',converted,1,
    items=>items.map(({id,type,text,bounds,resourceId})=>({id,type,text,bounds,resourceId})));
  const {content:{presentation}}=await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'});
  assert.equal(presentation.slides.length,2);
  const pictures=presentation.slides.map(slide=>slide.elements.filter(shape=>shape.type==='image'));
  assert.deepEqual(pictures.map(values=>values.length),[1,1]);
  assert.deepEqual(pictures.map(([{bounds:{x,y,width,height}}])=>[x,y,width,height]),
    [[0,0,4826000,6350000],[0,1643673,4826000,3062654]]);
  await shot('pdf-82-downloaded-native-powerpoint-reopened');
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(saved,join(savedChecklistSamples,converted));
  }
  const titles=presentation.slides.map(slide=>slide.elements.find(e=>e.type==='shape'&&e.text));
  assert.deepEqual(titles.map(t=>t.text),['Harbor north portrait','Harbor south landscape']);
  const shape=id=>nativeSlide+' [data-slide-shape="'+id+'"]';
  const key=async(key,windowsVirtualKeyCode)=>{
    for (const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode});
  };
  const focus=async id=>{
    await hit('select converted drawing '+id,shape(id));
    await evaluate(ui(shape(id))+'.focus({preventScroll:true})');
  };
  const replacement='Harbor west';
  await commit('edit-text',async()=>{
    await focus(titles[0].id);
    await key('F2',113);
    await wait(slideTextEditor,'edit converted PDF text');
    await replaceSlideTextInput(context,slideTextEditor,replacement);
  },async(before,after)=>{
    assert.deepEqual(after,before.map(x=>x.id===titles[0].id?{...x,text:replacement}:x));
    return {before:titles[0].text,after:replacement};
  });
  await commit('move-image',async()=>{
    await focus(pictures[0][0].id);
    await key('ArrowRight',39);
  },async(before,after)=>{
    const x=after.find(e=>e.type==='image').bounds.x;
    assert(x>0);
    assert.deepEqual(after,before.map(e=>e.type==='image'?{...e,bounds:{...e.bounds,x}}:e));
    return {x};
  });
  await finish(['PDF-E215','U-S03'],{first,second,titles:titles.map(t=>t.text)});
  assert.deepEqual(readFileSync(join(project,fixture)),original);
  await toggleMax(false);
}

const editable='pdf-11-native-presentation.pdf';
export const pdfCoreSlideFixtures=[editable];
export async function checkPdfCoreSlidesDesktop(ctx){
  const {openOffice,activeDocument,host,until,evaluate,ui,project,call,hit,valueOf,waitForForm,
    shot,toggleMax,resize,savedChecklistSamples,workspace,saveDocument}=ctx;
  const {reopenConvertedOffice}=await import('./check-pdf-docx-conversion-desktop.mjs');
  const {execFileSync}=await import('node:child_process');
  const {readFileSync}=await import('node:fs');
  const nativeSlide='.document-body .slide-surface[data-document-page="1"]:not([hidden])';
  const modal='.pdf-pptx-conversion[open]';
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const name=editable.replace('.pdf','.pptx'),path=join(project,name);
  const original=readFileSync(join(project,editable));
  await resize(1540,990);
  await openOffice(editable,'.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page');
  if((await status()).mode!=='edit')await hit('edit the PDF','button.document-mode[aria-label="编辑"]');
  await hit('open conversion','[role=tab][aria-label="转换"]');
  await hit('open PowerPoint settings','button[aria-label="预览转 PowerPoint"]');
  await valueOf('.form-popover input[aria-label="转换页码范围"]','1');
  await valueOf('.form-popover select[aria-label="版面模式"]','editable');
  await hit('convert to objects','.form-popover button[type=submit]');
  await waitForForm();
  await until(()=>evaluate(`${ui(modal+' .slide-surface')}?.textContent.includes('Quay lift briefing')`),'render the native slide preview');
  assert.match(await evaluate(ui(modal+' summary')+'.textContent'),/文本框 6 · 路径 2/);
  const activeStyles = () => evaluate("Array.from(document.head.querySelectorAll('style[data-document-ui]'), s=>s.dataset.documentUi).sort().join(',')");
  assert.equal(await activeStyles(), 'pdf,pptx');
  await shot('editable-native-preview');
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:project});
  await hit('download editable presentation',modal+' button[aria-label="下载 PPTX"]');
  await until(()=>existsSync(path),'presentation file available');
  await call('Page.setDownloadBehavior',{behavior:'default'});
  if(savedChecklistSamples)copyFileSync(path,join(savedChecklistSamples,'before-'+name));
  await hit('close preview',modal+' button[aria-label="关闭"]');
  await until(async () => await activeStyles() === 'pdf', 'unmount the converted preview and retain the PDF editor');
  await toggleMax(false);
  await valueOf('select[aria-label="文件工作区"]',workspace.id);
  await openOffice(name,nativeSlide);
  if((await status()).mode!=='edit')await hit('edit the converted slide','button.document-mode[aria-label="编辑"]');
  await until(async()=>(await status()).mode==='edit','editable PowerPoint file');
  const projectSlide=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'})).content.presentation.slides[0];
  const slide=await projectSlide();
  const title=slide.elements[2];
  const initial=title.bounds;
  const replacement='Harbor briefing';
  assert.equal(title.text,'Quay lift briefing');
  const moved={...initial,x:initial.x+127000};
  const reference=slide.elements[1].bounds;
  await host.runtime.dispatch('document.command',{id:await activeDocument(),revision:(await status()).revision,
    command:{kind:'document.batch',commands:[
      {kind:'presentation.setShapeText',slideId:slide.id,shapeId:title.id,paragraphs:[{runs:[{text:replacement,fontSize:27,color:'#FFFFFF'}]}]},
      {kind:'presentation.setShapeTransform',slideId:slide.id,shapeId:title.id,bounds:moved}]}});
  const check=async(after)=>until(async()=>{
    const {elements}=await projectSlide();
    const value=after?replacement:title.text;
    return elements[2].text===value&&elements[2].bounds.x===(after?moved:initial).x&&
      elements[1].bounds.x===reference.x&&elements.length===8&&
      await evaluate(`${ui(nativeSlide)}?.textContent.includes(${JSON.stringify(value)})`);
  },'native slide shape text and position '+after);
  await check(true);
  await hit('undo the movement and text','.office-quick-actions button[aria-label="撤销"]:enabled');
  await check(false);
  await hit('redo the movement and text','.office-quick-actions button[aria-label="重做"]:enabled');
  await check(true);
  await saveDocument();
  await reopenConvertedOffice(ctx,name,nativeSlide);
  await check(true);
  await shot('native-slide-modified-reopened');
  if(savedChecklistSamples)copyFileSync(path,join(savedChecklistSamples,'after-'+name));
  execFileSync(process.env.MOKREW_PDF_PYTHON??'python3',['-c',
    'from pptx import Presentation;import sys;s=Presentation(sys.argv[1]).slides[0].shapes;assert len(s)==8 and s[2].text=="Harbor briefing" and s[2].left==int(sys.argv[2]) and s[1].left==28*12700',path,String(moved.x)]);
  assert.deepEqual(readFileSync(join(project,editable)),original);
}
