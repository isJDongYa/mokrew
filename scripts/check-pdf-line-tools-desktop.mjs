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

const fixture='pdf-ui-overlap-routing-20261210.pdf';
export const pdfLineToolsFixtures=[fixture];

export async function checkPdfLineToolsDesktop({activeDocument,call,evaluate,hit,host,openOffice,project,reopenSavedOffice,
  resize,saveDocument,savedChecklistSamples,shot,ui,until,valueOf}) {
  const stage='.pdf-stage[data-page="1"]:not([hidden])';
  const canvas=stage+' canvas.pdf-page';
  const sketch=stage+' .pdf-annotation-sketch';
  const selected=stage+' .pdf-selected-annotation';
  const grips=stage+' .pdf-annotation-vertices';
  const ribbon=name=>'.document-ribbon button[aria-label='+JSON.stringify(name)+']:enabled';
  const path=join(project,fixture);
  const original=readFileSync(path);
  const page=async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content.pages[0];
  const lines=async()=> (await page()).annotations.filter(item=>item.subtype==='Line');
  const history=async()=> (await host.runtime.dispatch('document.status',{id:await activeDocument()})).cursor;
  const key=(type,key,code,windowsVirtualKeyCode,modifiers=0)=>call('Input.dispatchKeyEvent',{type,key,code,windowsVirtualKeyCode,modifiers});
  const step=(type,at,modifiers=0)=>call('Input.dispatchMouseEvent',{type,...at,button:'left',
    buttons:type==='mouseReleased'?0:1,clickCount:type==='mouseMoved'?0:1,modifiers});
  const close=(a,b)=>Array.isArray(a) && a.length===b.length && a.every((value,index)=>Math.abs(value-b[index])<.4);
  const undo=()=>hit('undo the chosen line edit','.office-quick-actions button[aria-label="撤销"]:enabled');
  const redo=()=>hit('redo the chosen line edit','.office-quick-actions button[aria-label="重做"]:enabled');
  async function at(x,y) {
    return until(()=>evaluate('(() => {const p='+ui(stage)+';if(!p?.querySelector("canvas"))return;'
      +'const b=p.getBoundingClientRect(),x=b.left+b.width*'+x+'/510,y=b.top+b.height*(1-'+y+'/380);'
      +'return p.contains(document.elementFromPoint(x,y)) && {x,y};})()'),'reach the exact native page point');
  }
  async function begin(kind,from,to) {
    await hit('arm '+kind,ribbon(kind));
    await shot(kind==='箭头批注'?'pdf-line-arm-arrow':'pdf-line-arm-straight');
    const start=await at(...from),end=await at(...to);
    await step('mousePressed',start);
    await step('mouseMoved',end);
    return end;
  }
  async function select(item,where) {
    const point=await at(...where);
    await step('mousePressed',point);
    await step('mouseReleased',point);
    await until(()=>evaluate(ui(selected)+'?.dataset.annotationId==='+JSON.stringify(item.id)),'select the exact native line from its body');
  }
  await resize(1590,1050);
  await openOffice(fixture,canvas);
  await hit('fit the actual annotation source','button[aria-label="适应整页"]');
  await hit('edit the current PDF sample copy','button.document-mode[aria-label="编辑"]');
  await hit('show the annotation tools','.document-ribbon [role=tab][aria-label="批注"]');
  const short=await begin('直线批注',[275,60],[384,78]);
  await until(()=>evaluate(ui(sketch)+'?.dataset.mode==="line" && !'+ui(sketch+' [data-pdf-arrow-head]')+'?.hasAttribute("points")'),
    'preview a straight line without an arrowhead');
  await step('mouseReleased',short);
  const line=await until(async()=> (await lines()).find(item=>item.lineEndings?.every(end=>end==='None')),'write a straight line annotation');
  assert.ok(close(line.linePoints,[275,60,384,78]));
  await until(()=>evaluate(ui(selected)+'?.dataset.annotationId==='+JSON.stringify(line.id)),'select the first placed line before the next gesture');
  await hit('open the visible navigation tools','.document-ribbon [role=tab][aria-label="开始"]');
  await hit('fit the first sheet after selecting its new line','.document-ribbon button[aria-label="适应整页"]');
  await hit('resume annotations','.document-ribbon [role=tab][aria-label="批注"]');
  await until(()=>evaluate(`(()=>{
    const view=${ui('.pdf-document')},page=${ui(stage)};
    if(!page?.querySelector('canvas'))return;
    view.scrollTo(0,0);
    return Math.abs(view.getBoundingClientRect().top-page.getBoundingClientRect().top)<22;
  })()`),'align the first paper before placing the arrow');
  const end=await begin('箭头批注',[271,173],[410,207]);
  await until(()=>evaluate(ui(sketch+' [data-pdf-arrow-head]')+'?.getAttribute("points")?.trim().split(/\\s+/).length===3'),
    'paint a native-direction arrowhead in the temporary sketch');
  const hint=stage+' .pdf-sketch-hint';
  await until(()=>evaluate(ui(hint)+'?.textContent.match(/pt.*1[2345][.°]/)'), 'show live page length and angle');
  await key('keyDown','Shift','ShiftLeft',16,8);
  await until(()=>evaluate(ui(hint)+'?.textContent.endsWith("0°")'),'lock the arrow preview to a horizontal angle immediately');
  await shot('pdf-arrow-preview-length-angle-and-head');
  await key('keyUp','Shift','ShiftLeft',16);
  await until(()=>evaluate(ui(hint)+'?.textContent.match(/pt.*1[2345][.°]/)'), 'release the angle lock during the same gesture');
  await key('keyDown','Shift','ShiftLeft',16,8);
  await step('mouseReleased',end,8);
  await key('keyUp','Shift','ShiftLeft',16);
  const arrow=await until(async()=> (await lines()).find(item=>item.lineEndings?.[1]==='OpenArrow'),'write both arrow points and the native head');
  assert.ok(close(arrow.linePoints,[271,173,271+Math.hypot(139,34),173]),JSON.stringify(arrow.linePoints));
  await until(()=>evaluate('!'+ui(sketch)),'clear the draft when the actual annotation is committed');
  await until(()=>evaluate(ui(selected)+'?.dataset.annotationId==='+JSON.stringify(arrow.id)),'automatically select the new native arrow');

  const tip=grips+' [data-pdf-annotation-vertex="1"]';
  await until(()=>evaluate('document.querySelectorAll('+JSON.stringify(grips+' button')+').length===2'),'expose independent endpoint grips');
  const handle=await until(()=>evaluate('(() => {const tip='+ui(tip)+';if(!tip)return;const b=tip.getBoundingClientRect();'
    +'const x=b.left+b.width/2,y=b.top+b.height/2;return tip.contains(document.elementFromPoint(x,y))&&{x,y};})()'),'hit the actual arrow’s endpoint grip');
  const tipTo=await at(416,202);
  await step('mousePressed',handle);
  await step('mouseMoved',tipTo);
  await until(()=>evaluate('Boolean('+ui(grips+'[data-dragging]')+')'),'preview the endpoint-only move');
  await step('mouseReleased',tipTo);
  const stretched=await until(async()=> (await lines()).find(item=>item.id===arrow.id && close(item.linePoints,[271,173,416,202])),
    'update only the selected endpoint');
  assert.equal(await history(),3);
  await undo();
  await until(async()=> (await lines()).some(item=>item.id===arrow.id && close(item.linePoints,arrow.linePoints)),
    'restore the original arrow endpoint after undo');
  await redo();
  await until(async()=> (await lines()).some(item=>item.id===arrow.id && close(item.linePoints,stretched.linePoints)),
    'redo only the arrow endpoint move');
  const middle=[343.5,187.5];
  await select(stretched,middle);
  const from=await at(...middle),to=await at(363.5,198.5);
  await step('mousePressed',from);
  await step('mouseMoved',to,1);
  await until(()=>evaluate('Boolean('+ui(stage+' .pdf-annotation-transform[data-pdf-image-dragging]')+')'),'preview moving the entire line by its body');
  await step('mouseReleased',to,1);
  const moved=await until(async()=> (await lines()).find(item=>item.id===arrow.id && close(item.linePoints,[291,184,436,213])),
    'move both endpoints together');
  const latest=await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1,textHitGeometry:true});
  await until(()=>evaluate(ui(stage+' .pdf-surface')+'?.dataset.pdfRevision==='+JSON.stringify(String(latest.content.astRevision.revision))),
    'wait for the selected arrow tools to receive the committed geometry revision');
  await hit('set the native line width',ribbon('编辑批注'));
  await valueOf('.form-popover input[aria-label="线宽"]','3');
  await hit('apply the selected arrow stroke setting','.form-popover button[type=submit]:enabled');
  let notice;
  await until(async()=>{
    notice=await evaluate(ui('#notice')+'?.textContent') || notice;
    return await evaluate('!'+ui('.form-popover'));
  },'close the updated line appearance settings').catch(async error=>{
    await shot('pdf-line-width-diagnostic');
    const controls=await evaluate('Array.from(document.querySelectorAll(".form-popover input,.form-popover select"),control=>({name:control.getAttribute("aria-label"),value:control.value,valid:control.validity.valid}))');
    throw new Error(error.message+' '+(notice||'')+' '+JSON.stringify(controls),{cause:error});
  });
  await until(async()=> (await lines()).some(item=>item.id===arrow.id && item.borderStyle.width===3),'write the stroke width to the arrow dictionary');
  assert.deepEqual(readFileSync(path),original);
  await saveDocument();
  if (savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'pdf-lines-and-arrow-reopened.pdf'));
  await reopenSavedOffice(fixture,canvas);
  const saved=await lines();
  assert.ok(saved.some(item=>item.id===line.id && close(item.linePoints,line.linePoints)));
  assert.ok(saved.some(item=>item.id===arrow.id && item.borderStyle.width===3 && item.lineEndings[1]==='OpenArrow'
    && close(item.linePoints,moved.linePoints)));
  await shot('pdf-native-line-and-arrow-reopened');
  console.log('Verified straight and arrow gestures, live angle and length, Shift lock, independent endpoint edits, line movement, stroke width and actual saved output.');
}
