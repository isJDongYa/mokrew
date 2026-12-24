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
import { copyFileSync,readFileSync } from 'node:fs';
import { join } from 'node:path';

const fixture='pdf-01-operations-report.pdf';
export const pdfTextRotationFixtures=[fixture];

export async function checkPdfTextRotationDesktop({activeDocument,call,evaluate,hit,host,openOffice,project,reopenSavedOffice,
  resize,saveDocument,savedChecklistSamples,shot,ui,until}) {
  const stage='.pdf-stage[data-page="1"]:not([hidden])';
  const canvas=stage+' canvas.pdf-page';
  const rotator=stage+' [data-pdf-text-block-handle="rotate"]';
  const inline=stage+' .pdf-inline-text :is(input,textarea)';
  const term='Record NB-001';
  const witness='Record NB-002';
  const before=readFileSync(join(project,fixture));
  const scene=async page=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page,textHitGeometry:true})).content.pages[0];
  const run=async page=>(await scene(page)).textItems.find(item=>item.text.startsWith(page===1?term:witness));
  const angle=item=>Math.atan2(item.transform[1],item.transform[0])*180/Math.PI;
  const needle=term+' ROTATED';
  const clickAt=async(point,count=1)=>{
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...point,button:'left',buttons:1,clickCount:count});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...point,button:'left',clickCount:count});
  };
  const textPoint=()=>until(()=>evaluate(`(() => {
    const target=[...document.querySelectorAll(${JSON.stringify(stage+' .pdf-text [data-pdf-inline-text-target]')})].find(item=>item.textContent.startsWith(${JSON.stringify(term)}));
    if(!target?.firstChild)return;
    const range=document.createRange();range.setStart(target.firstChild,5);range.setEnd(target.firstChild,6);
    const b=range.getBoundingClientRect();const x=b.left+b.width/2,y=b.top+b.height/2;
    if(target.contains(document.elementFromPoint(x,y)))return {x,y};
  })()`),'hit an actual glyph of the block');

  await resize(1510,1010);
  await openOffice(fixture,canvas);
  await hit('fit the entire PDF page','button[aria-label="适应整页"]');
  await hit('enter native PDF text editing','button.document-mode[aria-label="编辑"]');
  await hit('show native PDF content tools','.document-ribbon [role=tab][aria-label="编辑"]');
  const originalRun=await run(1);
  const originalNeighbor=await run(2);
  const block=(await scene(1)).textBlocks.find(item=>item.text.startsWith(term));
  assert.equal(block.canRotate,true);
  assert.equal(angle(originalRun),0);
  await clickAt(await textPoint());
  const start=await until(()=>evaluate(`(() => {const e=${ui(rotator)};if(!e)return;
    const b=e.getBoundingClientRect(),x=b.left+b.width/2,y=b.top+b.height/2;
    if(e.contains(document.elementFromPoint(x,y)))return{x,y};})()`),'locate the text rotation control');
  const center=await evaluate(`(() => {
     const b=${ui(stage)}.getBoundingClientRect();
     return {x:b.left+b.width*${(block.bounds[0]+block.bounds[2])/2/612},y:b.top+b.height*${1-(block.bounds[1]+block.bounds[3])/2/792}};
  })()`);
  const dx=start.x-center.x,dy=start.y-center.y;
  const end={x:center.x+.8660254038*dx+.5*dy,y:center.y+.8660254038*dy-.5*dx};
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...start,button:'left',buttons:1,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...end,button:'left',buttons:1,modifiers:8});
  await until(()=>evaluate(ui(stage+' .pdf-image-angle:not([hidden])')+'?.textContent==="30°"'),'show the snapped text rotation angle on the page');
  await shot('pdf-text-block-rotation-draft');
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...end,button:'left',clickCount:1,modifiers:8});
  await until(async()=>Math.abs(angle(await run(1))-30)<.01,'commit the native text matrix as one transaction');
  assert.deepEqual((await run(2)).transform,originalNeighbor.transform);
  await hit('undo the native text rotation','.office-quick-actions button[aria-label="撤销"]:enabled');
  await until(async()=>angle(await run(1))===0,'restore the original orientation');
  await hit('redo the native text rotation','.office-quick-actions button[aria-label="重做"]:enabled');
  await until(async()=>Math.abs(angle(await run(1))-30)<.01,'restore the committed orientation');
  const cssAngle=await until(()=>evaluate(`(() => {
    const span=[...document.querySelectorAll(${JSON.stringify(stage+' .pdf-text span')})].find(item=>item.textContent.startsWith(${JSON.stringify(term)}));
    return span?.style.transform.includes('rotate(-0.52') && span.style.transform;
  })()`),'project the new orientation in the actual editable text layer');
  assert.match(cssAngle,/rotate\(-0\.52/u);
  await clickAt(await textPoint());
  await clickAt(await textPoint(),2);
  await until(()=>evaluate('document.activeElement === '+ui(inline)),'hit and focus the rotated native text directly');
  await evaluate(`${ui(inline)}.select()`);
  await call('Input.insertText',{text:needle});
  await call('Input.dispatchKeyEvent',{type:'keyDown',key:'Enter',code:'Enter',windowsVirtualKeyCode:13,modifiers:4});
  await call('Input.dispatchKeyEvent',{type:'keyUp',key:'Enter',code:'Enter',windowsVirtualKeyCode:13,modifiers:4});
  await until(async()=> (await run(1))?.text===needle,'commit the rotated in-page text draft');
  assert.equal(readFileSync(join(project,fixture)).equals(before),true);
  await saveDocument();
  if(savedChecklistSamples) copyFileSync(join(project,fixture),join(savedChecklistSamples,'pdf-rotated-native-text-reopened.pdf'));
  await reopenSavedOffice(fixture,canvas);
  const reopened=await run(1);
  assert.equal(reopened.text,needle);
  assert.ok(Math.abs(angle(reopened)-30)<.01);
  assert.equal(reopened.fontName,originalRun.fontName);
  await shot('pdf-text-rotation-reopened');
  console.log('Verified native text block rotation, glyph hit, in-place input, history and saved page recalc.');
}
