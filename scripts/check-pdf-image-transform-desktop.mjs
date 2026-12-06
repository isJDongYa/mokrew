import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

const pdf='pdf-57-image-transform-input.pdf';
export const pdfImageTransformFixtures=[['pdf-57-canal-shared-image-occurrences.pdf',pdf]];
const canvas='.pdf-stage[data-page="1"] canvas.pdf-page';
const matrix=[126,0,0,76,50,180];

export async function checkPdfImageTransformDesktop(context) {
  const {activeDocument,evaluate,hit,host,openOffice,passed,project,reopenSavedOffice,resize,saveDocument,
    savedChecklistSamples,shot,ui,until}=context;
  const source=join(project,pdf);
  const before=readFileSync(source);
  const preview=async page=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page})).content.pages[0];
  const pixel=async (x,y)=>evaluate(`(() => {
    const paper=${ui(canvas)};
    if (!paper?.width) return;
    const data=paper.getContext('2d').getImageData(Math.floor(paper.width*${x/520}),Math.floor(paper.height*${1-y/370}),1,1).data;
    return [data[0],data[1],data[2]].map(channel=>Math.round((channel*data[3]+255*(255-data[3]))/255));
  })()`);
  const paper=async()=>until(()=>evaluate(`(() => { const area=${ui(canvas)}?.getBoundingClientRect();
    return area?.width && {left:area.left,top:area.top,width:area.width,height:area.height}; })()`),'mount the native image canvas');
  await resize(1530,980);
  await openOffice(pdf,canvas);
  await hit('fit the entire PDF paper','button[aria-label="适应整页"]');
  await until(async()=>JSON.stringify(await pixel(165,248))==='[255,255,255]','review the empty source region before resizing');
  await hit('enter the PDF native editor','button.document-mode[aria-label="编辑"]');
  await until(()=>evaluate(`Boolean(${ui('.pdf-stage[data-page="1"] [data-office-pdf-text]')})`),'the edited page mounts before targeting its image');
  const area=await paper();
  await evaluate(`${ui(canvas)}.dispatchEvent(new PointerEvent('pointerup',{bubbles:true,button:0,
    clientX:${area.left+area.width*85/520},clientY:${area.top+area.height*(1-210/370)}}))`);
  const handle='.pdf-image-transform-handle[data-pdf-image-corner="1,1"]';
  await until(()=>evaluate(`document.querySelectorAll('.pdf-image-transform button').length===4 && ${ui(handle)}?.getBoundingClientRect().width>4`),
    'show four physical transform handles around the selected image');
  await shot('checklist-pdf-image-transform-handles');
  const point=await evaluate(`(() => { const handle=${ui(handle)}, box=handle.getBoundingClientRect();
    return {x:box.left+box.width/2,y:box.top+box.height/2}; })()`);
  const dx=area.width*22.7/520,dy=area.height*18.5/370;
  await evaluate(`(() => {
    const handle=${ui(handle)};
    const start={bubbles:true,button:0,pointerId:233,clientX:${point.x},clientY:${point.y}};
    handle.dispatchEvent(new PointerEvent('pointerdown',start));
    const finish={...start,shiftKey:true,clientX:${point.x+dx},clientY:${point.y-dy}};
    handle.dispatchEvent(new PointerEvent('pointermove',finish));
    handle.dispatchEvent(new PointerEvent('pointerup',finish));
  })()`);
  await until(async()=> (await preview(1)).images.some(item=>JSON.stringify(item.transform)===JSON.stringify(matrix)),
    'resizing with Shift snaps both target coordinates to the eight-point grid');
  assert.deepEqual((await preview(1)).images[1].transform,[100,0,0,60,250,180]);
  const expanded=await until(async()=>{ const rgb=await pixel(165,248);return rgb && rgb.some(channel=>channel<230) && rgb },
    'the resized native image paints inside the previously blank region');
  await saveDocument();
  assert.deepEqual(readFileSync(source).subarray(0,before.length),before);
  await reopenSavedOffice(pdf,canvas);
  assert.deepEqual((await preview(1)).images[0].transform,matrix);
  assert.deepEqual((await preview(2)).images[0].transform,[100,0,0,60,50,180]);
  await until(async()=>JSON.stringify(await pixel(165,248))===JSON.stringify(expanded),'the resized native geometry paints again after completely reopening');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(source,join(savedChecklistSamples,'pdf-57-transform-handles-native-reopened.pdf'));
  }
  await shot('checklist-pdf-image-transform-saved-reopened');
  passed('PDF-E044','PDF-E045','PDF-E051');
}
