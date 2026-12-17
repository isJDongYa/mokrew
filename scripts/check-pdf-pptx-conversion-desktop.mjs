import assert from 'node:assert/strict';
import {copyFileSync,existsSync,mkdirSync} from 'node:fs';
import {join} from 'node:path';
import {readFileSync} from 'node:fs';
import {tableDriver} from './check-pptx-table-menu-desktop.mjs';
import {replaceSlideTextInput,slideTextEditor} from './check-pptx-text-input.mjs';

const fixture='pdf-82-mixed-page-powerpoint-conversion.pdf';
const converted=fixture.replace(/\.pdf$/u,'.pptx');
export const pdfPptxConversionFixtures=[fixture];

export async function checkPdfPptxConversionDesktop(context) {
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
  await hit('select the conversion ribbon',ribbon+'[role=tab][aria-label="转换"]');
  await hit('open editable-slide conversion settings',ribbon+'button[aria-label="预览转 PowerPoint"]');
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
