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
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

const fixture = 'pdf-09-page-organization.pdf';
export const pdfPageCropFixtures = [fixture];

export async function checkPdfPageCropDesktop({ activeDocument, call, evaluate, hit, host, openOffice, project,
  reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, ui, until, valueOf }) {
  const page4 = '.pdf-stage[data-page="4"]:not([hidden])';
  const controls = page4 + ' .pdf-page-crop-controls';
  const field = label => controls+' input[aria-label='+JSON.stringify(label+' (pt)')+']';
  const range = controls+' select[aria-label="应用范围"]';
  const original = readFileSync(join(project,fixture));
  const preview = async page => (await host.runtime.dispatch('document.preview',{id:await activeDocument(),page})).content.pages[0];
  const status = async () => host.runtime.dispatch('document.status',{id:await activeDocument()});
  const undo = () => hit('undo the native crop','.office-quick-actions button[aria-label="撤销"]:enabled');
  const redo = () => hit('redo the native crop','.office-quick-actions button[aria-label="重做"]:enabled');
  const clickApply = () => hit('apply the crop to the selected page range', controls+' button[aria-label="应用裁剪"]:enabled');
  const matches = (actual, expected) => actual.length === expected.length && actual.every((item,index)=>Math.abs(item-expected[index])<.25);
  const checkCrop = (page, box, message) => until(async()=> matches((await preview(page)).cropBox,box),message);
  const origins = new Map();
  const margins = () => evaluate(`['左','下','右','上'].map(label=>document.querySelector(${JSON.stringify(controls)}+' input[aria-label="'+label+' (pt)"]').valueAsNumber)`);
  async function draw() {
    await until(()=>evaluate(`Boolean(${ui(page4+' canvas.pdf-page')} && ${ui('.pdf-page-status')}?.textContent.includes('4 / 6'))`),
      'activate page four in the current editor before arming crop');
    await hit('start direct page cropping','.document-ribbon button[aria-label="在页上裁剪"]');
    await until(()=>evaluate(`${ui('.pdf-document')}?.dataset.pdfDrawing==='crop-area'`),'arm the crop drag on the active view');
    const points = await until(()=>evaluate(`(() => {
      const stage=${ui(page4)};
      const box=stage?.getBoundingClientRect();
      if(!box?.height) return;
      const [a,b]=[[.12,.18],[.82,.69]].map(([x,y])=>({x:box.left+box.width*x,y:box.top+box.height*y}));
      return [a,b].every(({x,y})=>stage.contains(document.elementFromPoint(x,y))) && [a,b];
    })()`),'expose the rotated source paper within the canvas');
    await evaluate(`(() => {
      window.pdfCropProbe?.stop();
      const controller=new AbortController(), events=[];
      window.pdfCropProbe={events,stop:()=>controller.abort()};
      for (const type of ['pointerdown','pointermove','pointerup','gotpointercapture','lostpointercapture']) {
        window.addEventListener(type,event=>{
          events.push({type,className:event.target?.getAttribute?.('class'),stage:event.target?.closest?.('.pdf-stage')?.dataset.page,
            drawing:${ui('.pdf-document')}?.dataset.pdfDrawing,id:event.pointerId,buttons:event.buttons});
        },{capture:true,signal:controller.signal});
      }
    })()`);
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...points[0],button:'left',buttons:1,clickCount:1});
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...points[1],button:'left',buttons:1});
    try {
      await until(()=>evaluate('Boolean('+ui(page4+' .pdf-annotation-sketch[data-area=true]')+')'),'show the crop rectangle as it is drawn');
    } catch (error) {
      const state=await evaluate(`({events:window.pdfCropProbe.events,tool:${ui('.pdf-document')}?.dataset,
        focused:document.activeElement?.getAttribute('aria-label')})`);
      throw new Error(error.message+' '+JSON.stringify(state),{cause:error});
    }
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...points[1],button:'left',clickCount:1});
    await until(()=>evaluate(`document.querySelectorAll(${JSON.stringify(page4+' .pdf-page-crop-handle')}).length===8`),'mount the eight crop edges and corners');
    await evaluate('window.pdfCropProbe.stop()');
    const blocked = await evaluate(`[...document.querySelectorAll(${JSON.stringify(page4+' .pdf-page-crop-handle')})]
      .filter(h=>{const b=h.getBoundingClientRect();return !h.contains(document.elementFromPoint(b.x+b.width/2,b.y+b.height/2))})
      .map(h=>h.dataset.pdfCropEdges)`);
    assert.deepEqual(blocked,[],'all crop handles remain available beside wrapped margin controls');
    await shot('pdf-crop-eight-edges-visible');
  }
  const baseline = [34,40,760,580];
  await resize(1560,1030);
  await openOffice(fixture,'.pdf-stage[data-page="1"] canvas.pdf-page');
  await hit('fit the whole paper','button[aria-label="适应整页"]');
  await valueOf('.document-reading-controls input[aria-label="页码"]','4');
  await until(()=>evaluate(ui('.pdf-page-status')+'?.textContent.includes("4 / 6 · CAL-8")'),'navigate to the labelled rotated page');
  await hit('open editable page tools','button.document-mode[aria-label="编辑"]');
  await hit('show page tools','.document-ribbon [role=tab][aria-label="页面"]');
  for (const number of [1,2,3,4,5,6]) origins.set(number,await preview(number));
  assert.deepEqual(origins.get(4).cropBox,baseline);
  assert.deepEqual(origins.get(4).mediaBox,[4,6,796,618]);
  assert.equal(origins.get(4).rotation,90);
  const unit = origins.get(4).userUnit || 1;
  await draw();
  const geometry = await margins();
  assert.ok(matches(geometry,[.18*726,.12*540,.31*726,.18*540].map(value=>value*unit)),JSON.stringify(geometry));
  assert.equal((await status()).cursor,0);
  assert.match(await evaluate(ui(controls+' [role=status]')+'.textContent'),/裁剪只改变可见范围/u);
  assert.equal(await evaluate(`getComputedStyle(${ui(page4+' .pdf-page-crop path')}).fill`),'rgba(16, 12, 9, 0.48)');
  const handle = page4+' [data-pdf-crop-edges="2"]';
  const point = await until(()=>evaluate(`(() => {
    const h=${ui(handle)},b=h.getBoundingClientRect(),x=b.left+b.width/2,y=b.top+b.height/2;
    return h.contains(document.elementFromPoint(x,y))&&{x,y};
  })()`),'target the actual rotated crop edge').catch(async error=>{
    await shot('pdf-crop-edge-blocked');
    console.error('Crop controls',await evaluate(`(()=>{
      const h=${ui(handle)},b=h.getBoundingClientRect();
      return JSON.stringify({edge:b.toJSON(),hit:document.elementFromPoint(b.left+b.width/2,b.top+b.height/2)?.outerHTML.slice(0,140),
        bounds:${ui(page4)}?.getBoundingClientRect().toJSON(),controls:${ui(controls)}?.getBoundingClientRect().toJSON()});
    })()`));
    throw error;
  });
  await evaluate(`(() => {
    const grip=${ui(handle)};
    grip.addEventListener('pointerdown',event=>{ window.pdfCropPointer=event.pointerId },{once:true});
    grip.addEventListener('gotpointercapture',()=>{ window.pdfCropCaptureStarted=true },{once:true});
  })()`);
  const capture = `${ui(handle)}?.hasPointerCapture(window.pdfCropPointer)`;
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...point,button:'left',buttons:1,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:point.x,y:point.y+1,button:'left',buttons:1});
  assert.equal(await evaluate(capture),false);
  assert.ok(matches(await margins(),geometry));
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:point.x,y:point.y+22,button:'left',buttons:1});
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:point.x,y:point.y+23,button:'left',buttons:1});
  await until(async()=>await evaluate(`window.pdfCropCaptureStarted && ${capture}`) && (await margins())[2]<geometry[2]-1,
    'a real crop handle drag gains capture and previews native geometry only after the threshold').catch(async error=>{
      await shot('pdf-crop-margin-check');
      console.error(JSON.stringify({point,geometry,margins:await margins(),captured:await evaluate(capture)}));
      throw error;
    });
  await evaluate(`${ui(handle)}.releasePointerCapture(window.pdfCropPointer)`);
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:point.x,y:point.y+27,button:'left',buttons:1});
  await until(async()=>await evaluate(capture)===false && matches(await margins(),geometry),
    'losing the real capture rolls the crop preview back to the start');
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',x:point.x,y:point.y+27,button:'left',clickCount:1});
  assert.equal((await status()).cursor,0);
  await shot('pdf-crop-capture-lost-restores-start');
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...point,button:'left',buttons:1,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:point.x,y:point.y+19,button:'left',buttons:1});
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',x:point.x,y:point.y+19,button:'left',clickCount:1});
  await until(async()=> (await margins())[2]<geometry[2]-1,'the right native margin follows a vertical drag on the rotated page');
  const corner=page4+' [data-pdf-crop-edges="0,3"]';
  const cornerStart=await evaluate(`(() => { const b=${ui(corner)}.getBoundingClientRect(); return {x:b.left+b.width/2,y:b.top+b.height/2}; })()`);
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...cornerStart,button:'left',buttons:1,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:cornerStart.x-16,y:cornerStart.y+15,button:'left',buttons:1});
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',x:cornerStart.x-16,y:cornerStart.y+15,button:'left',clickCount:1});
  await until(async()=>{
    const actual=await margins();
    return actual[0]>geometry[0]+1 && actual[3]>geometry[3]+1;
  },'move both native edges from the corner on the rotated paper');
  await valueOf(field('左'),'72');
  assert.equal((await margins())[0],72);
  await shot('pdf-crop-rotated-draft');
  await call('Input.dispatchKeyEvent',{type:'keyDown',key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await call('Input.dispatchKeyEvent',{type:'keyUp',key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await until(()=>evaluate('!'+ui(controls)),'Escape removes the crop draft');
  await checkCrop(4,baseline,'Escape keeps the original CropBox');

  await draw();
  const held=await evaluate(`(() => { const b=${ui(handle)}.getBoundingClientRect(); return {x:b.left+b.width/2,y:b.top+b.height/2}; })()`);
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...held,button:'left',buttons:1,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:held.x,y:held.y+16,button:'left',buttons:1});
  await until(async()=> (await margins())[2]<geometry[2]-1,'hold an active native crop drag before leaving edit mode');
  await hit('switch from the captured crop to reading mode','button.document-mode[aria-label="只读"]');
  await until(()=>evaluate('!'+ui(controls)),'the old crop overlay is removed when leaving edit mode');
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',x:held.x,y:held.y+16,button:'left',clickCount:1});
  await checkCrop(4,baseline,'releasing after a mode switch cannot write stale geometry');
  assert.equal((await status()).cursor,0);
  await hit('return to the current page editor','button.document-mode[aria-label="编辑"]');
  await until(()=>evaluate(`Boolean(${ui('button.document-mode[aria-label="只读"]:not([aria-busy])')} && ${ui(page4+' canvas.pdf-page')})`),
    'finish mounting the new editable view and its page');
  await hit('return to page tools','.document-ribbon [role=tab][aria-label="页面"]');

  await draw();
  await valueOf(field('左'),'72');
  await valueOf(field('下'),'40');
  await valueOf(field('右'),'65');
  await valueOf(field('上'),'52');
  const single = [34+72/unit,40+40/unit,760-65/unit,580-52/unit];
  await clickApply();
  await checkCrop(4,single,'write only the selected native page bounds');
  assert.deepEqual((await preview(4)).mediaBox,origins.get(4).mediaBox);
  await until(()=>evaluate(`Boolean(${ui('.office-nav [data-office-pdf-page="4"][aria-current="page"]')} && ${ui(handle)}===null)`),
    'keep the current thumbnail active and dismiss the old crop controls');
  const newRatio=(single[3]-single[1])/(single[2]-single[0]);
  await until(()=>evaluate(`(() => {
    const paper=${ui(page4)}?.getBoundingClientRect();
    const thumb=${ui('.office-nav [data-office-pdf-page="4"] canvas')};
    return paper?.height && Math.abs(paper.width/paper.height-${newRatio})<.01
      && thumb?.height && Math.abs(thumb.width/thumb.height-${newRatio})<.035;
  })()`),'reproject the active paper and its thumbnail to the cropped geometry');
  await undo();
  await checkCrop(4,baseline,'undo the native page crop');
  await redo();
  await checkCrop(4,single,'redo the native page crop');
  await undo();
  await checkCrop(4,baseline,'restore the geometry for the mixed page range test');
  await until(()=>evaluate('Boolean('+ui(page4+' canvas.pdf-page')+')'),'mount the restored page before the next drag');
  const edges=[['左','72'],['下','40'],['右','65'],['上','52']];
  const withMargins=async()=>{
    await draw();
    for (const [label,value] of edges) await valueOf(field(label),value);
  };
  const relative=number=>{
    const bounds=origins.get(number).cropBox;
    const w=bounds[2]-bounds[0],h=bounds[3]-bounds[1];
    return [bounds[0]+72/(726*unit)*w,bounds[1]+40/(540*unit)*h,bounds[2]-65/(726*unit)*w,bounds[3]-52/(540*unit)*h];
  };
  await hit('activate selection from the thumbnail organizer','.office-nav button[aria-label="组织页面"]');
  await evaluate(`${ui('.office-nav [data-office-pdf-page="2"]')}.dispatchEvent(new MouseEvent('click',{bubbles:true,metaKey:true}))`);
  await draw();
  const boundary=await evaluate(`(() => { const b=${ui(handle)}.getBoundingClientRect(); return {x:b.left+b.width/2,y:b.top+b.height/2}; })()`);
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...boundary,button:'left',buttons:1,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:boundary.x,y:boundary.y+16,button:'left',buttons:1});
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',x:boundary.x,y:boundary.y+16,button:'left',clickCount:1});
  await until(async()=>(await margins())[2]<geometry[2]-1,'move just the right edge before expanding page scope');
  const dragged=await margins();
  for(const [scope,count] of [['current',1],['selected',2],['odd',3],['all',6]]){
    await valueOf(range,scope);
    const summary=await evaluate(ui(controls+' [role=status]')+'.textContent');
    assert.ok(summary.startsWith(count+' 页') && summary.includes('框外内容仍可能保留'));
    assert.equal(summary.includes('90° × 1'),scope!=='odd');
    assert.match(summary,/关闭前可用「撤销」恢复各页原裁剪框/u);
    assert.ok(summary.includes('页码 '+{current:'4',selected:'2, 4',odd:'1, 3, 5',all:'1, 2, 3, 4, 5, 6'}[scope]+'。'));
    assert.deepEqual(await margins(),dragged);
    console.log('PDF-L105',scope,summary);
  }
  await shot('pdf-L105-range-check');
  for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await until(()=>evaluate('!'+ui(controls)),'escape the mixed-page preview');
  for(const [n,before] of origins)await checkCrop(n,before.cropBox,'preserve the original page '+n);
  for (const [scope,numbers] of [['selected',[2,4]],['even',[2,4,6]],['all',[1,2,3,4,5,6]]]) {
    await withMargins();
    await valueOf(range,scope);
    assert.match(await evaluate(ui(controls+' [role=status]')+'.textContent'),new RegExp('^'+numbers.length+' 页','u'));
    await clickApply();
    for (const number of [1,2,3,4,5,6]) await checkCrop(number,numbers.includes(number)?relative(number):origins.get(number).cropBox,
      'apply the '+scope+' scope on physical page '+number);
    await undo();
    for(const [n,before] of origins)await checkCrop(n,before.cropBox,'undo '+scope+' and restore original for page '+n);
    await until(()=>evaluate('Boolean('+ui(page4+' canvas.pdf-page')+')'),'repaint the original crop before selecting the next scope');
  }
  await draw();
  await valueOf(field('左'),'9999');
  await until(()=>evaluate(`${ui(controls+' button[aria-label="应用裁剪"]')}?.disabled && ${ui(controls+' [role=status]')}?.textContent.includes('至少')`),
    'reject a margin that would leave less than one point');
  for (const [label,value] of edges) await valueOf(field(label),value);
  await valueOf(range,'odd');
  assert.match(await evaluate(ui(controls+' [role=status]')+'.textContent'),/^3 页.*相同比例/u);
  await shot('pdf-crop-odd-pages-preview');
  await clickApply();
  const expected = new Map();
  for (const number of [1,2,3,4,5,6]) {
    const bounds = origins.get(number).cropBox;
    expected.set(number, number%2 ? relative(number) : bounds);
    await checkCrop(number,expected.get(number),'apply the correct proportional crop to page '+number);
  }
  await undo();await checkCrop(1,origins.get(1).cropBox,'undo odd page crop');
  await redo();await checkCrop(1,expected.get(1),'redo odd page crop');
  assert.deepEqual(readFileSync(join(project,fixture)),original);
  await saveDocument();
  if (savedChecklistSamples) copyFileSync(join(project,fixture),join(savedChecklistSamples,'pdf-page-crop-reopened.pdf'));
  await reopenSavedOffice(fixture,'canvas.pdf-page');
  for (const number of [1,2,3,4,5,6]) {
    await checkCrop(number,expected.get(number),'reopen the saved CropBox for page '+number);
    const current = await preview(number);
    assert.deepEqual(current.mediaBox,origins.get(number).mediaBox);
    assert.deepEqual(current.textItems.map(item=>item.text),origins.get(number).textItems.map(item=>item.text));
  }
  await shot('pdf-page-crop-reopened');
  await hit('show the editing entry from the reopened cropped file','button.document-mode[aria-label="编辑"]');
  await hit('locate the protection route named in the crop draft','.document-ribbon [role=tab][aria-label="保护"]');
  await until(()=>evaluate('Boolean('+ui('.document-ribbon button[aria-label="标记待遮盖区域"]:enabled')+')'),
    'the cropped document still has an explicit route to permanent removal');
  console.log('Verified rotated crop projection, corner and edge handles, capture loss, mode switch, numeric margins, cancel, undo/redo, mixed ranges, thumbnails and reopened native contents.');
}
